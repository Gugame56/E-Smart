// ==============================================================
// E-SMART OFFICE — AUTO CLONE & MAPPING SYSTEM
// คัดลอกโครงสร้างโฟลเดอร์ + ฐานข้อมูล + ทำ Auto-Mapping (SetSheet / SetFolder) + สร้างรายงาน Inventory
// สามารถรันตรงจาก Apps Script Editor (ฟังก์ชัน runCloneESmartOffice) หรือกดผ่านหน้าเว็บ (ตั้งค่า -> ชีทฐานข้อมูล)
// ==============================================================

const TARGET_DRIVE_FOLDER_ID = '1ujrcdpxurbVro6pYOi4-zUD_dCJvolb8';

const CLONE_CONFIG = {
    SOURCE_FOLDER_ID: '1kemc5tkunWyuzIlGP2GjVhSxF_Pub8Xc',        // ID โฟลเดอร์ต้นทาง (เว้นว่างไว้เพื่อใช้โฟลเดอร์ที่เก็บไฟล์หลักปัจจุบันอัตโนมัติ)
    DESTINATION_FOLDER_ID: '1ujrcdpxurbVro6pYOi4-zUD_dCJvolb8',   // ID โฟลเดอร์ปลายทาง
    MAIN_FILE_NAME: '',          // ชื่อไฟล์หลัก (เว้นว่างไว้เพื่อค้นหาไฟล์ที่มีชีท SetSheet & SetFolder อัตโนมัติ)
    NEW_AGENCY_NAME: '',         // ชื่อหน่วยงานใหม่ที่จะอัปเดตลง Setting!B4 (เว้นว่างไว้เพื่อใช้ชื่อเดิม)
    COPY_EXTERNAL_RESOURCES: true, // true = หากชีท/โฟลเดอร์ใน SetSheet หรือ SetFolder อยู่นอกโฟลเดอร์ต้นทาง จะคัดลอกมาไว้ในปลายทางด้วย
    REPORT_SHEET_NAME: 'Full_Inventory_Report'
};

// โครงสร้าง Mapping มาตรฐานของ E-Smart Office (ตรงตาม AppScript/doGet.js)
const ESMART_SETSHEET_MAPPING = [
    { cell: 'B1', key: 'SheetSetting', keywords: ['Setting', 'ตั้งค่า'] },
    { cell: 'B2', key: 'SheetUsers', keywords: ['Users', 'User', 'ผู้ใช้งาน'] },
    { cell: 'B3', key: 'SheetProfile', keywords: ['Profile', 'ประวัติ', 'พนักงาน'] },
    { cell: 'B4', key: 'SheetRequest', keywords: ['Request', 'คำขอ', 'ลา'] },
    { cell: 'B5', key: 'SheetForm', keywords: ['Form', 'แบบฟอร์ม', 'เอกสาร'] },
    { cell: 'B6', key: 'SheetLog', keywords: ['Log', 'Activity', 'กิจกรรม'] },
    { cell: 'B7', key: 'SheetEvaluate', keywords: ['Evaluate', 'ประเมิน'] },
    { cell: 'B8', key: 'SheetRoom', keywords: ['Room', 'ห้องประชุม'] },
    { cell: 'B9', key: 'SheetCar', keywords: ['Car', 'รถส่วนกลาง', 'ยานพาหนะ'] }
];

const ESMART_SETFOLDER_MAPPING = [
    { cell: 'B1', key: 'FolderUsers', keywords: ['Users', 'User', 'ผู้ใช้งาน'] },
    { cell: 'B2', key: 'FolderProfiles', keywords: ['Profile', 'Profiles', 'พนักงาน'] },
    { cell: 'B3', key: 'FolderForm', keywords: ['Form', 'Document', 'เอกสาร'] },
    { cell: 'B4', key: 'FolderRoom', keywords: ['Room', 'Meeting', 'ห้องประชุม'] },
    { cell: 'B5', key: 'FolderCar', keywords: ['Car', 'รถ'] }
];

/**
 * ฟังก์ชันสำหรับเชื่อมต่อฐานข้อมูล Google Sheets และสร้าง/เชื่อมต่อโฟลเดอร์ Google Drive ทันที
 */
function CONNECT_DATABASE_NOW() {
    return autoConnectDatabaseDriveFolder(TARGET_DRIVE_FOLDER_ID);
}

function autoConnectDatabaseDriveFolder(folderId) {
    const logArr = [];
    function logMsg(m) {
        Logger.log(m);
        logArr.push(m);
    }

    logMsg("=== เริ่มต้นเชื่อมต่อฐานข้อมูลจาก Google Drive Folder ===");
    logMsg("Target Folder ID: " + folderId);

    const ss = typeof getMainSpreadsheet === 'function' ? getMainSpreadsheet() : SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
        logMsg("ข้อผิดพลาด: ไม่พบ Spreadsheet หลัก");
        return { status: false, msg: "ไม่พบ Spreadsheet หลัก", logs: logArr };
    }
    logMsg("เชื่อมต่อกับ Spreadsheet หลัก: " + ss.getName() + " (" + ss.getId() + ")");

    let driveFolder = null;
    try {
        driveFolder = DriveApp.getFolderById(folderId);
        logMsg("เข้าถึงโฟลเดอร์ Google Drive สำเร็จ: " + driveFolder.getName());
    } catch (e) {
        logMsg("ข้อผิดพลาดในการเข้าถึงโฟลเดอร์ Google Drive: " + e.message);
        return { status: false, msg: "ไม่สามารถเข้าถึงโฟลเดอร์ Drive ได้: " + e.message, logs: logArr };
    }

    // 1. ตรวจสอบ/สร้างชีท SetSheet
    let setSheet = ss.getSheetByName('SetSheet');
    if (!setSheet) {
        setSheet = ss.insertSheet('SetSheet');
        logMsg("สร้างแท็บ SetSheet เรียบร้อย");
    }
    const defaultSheetLabels = [
        ['Setting', ''],
        ['Users', ''],
        ['Profile', ''],
        ['Request', ''],
        ['Form', ''],
        ['Log', ''],
        ['Evaluate', ''],
        ['Room', ''],
        ['Car', '']
    ];
    for (let r = 0; r < defaultSheetLabels.length; r++) {
        if (!setSheet.getRange(r + 1, 1).getValue()) {
            setSheet.getRange(r + 1, 1).setValue(defaultSheetLabels[r][0]);
        }
    }

    // 2. ตรวจสอบ/สร้างชีท SetFolder
    let setFolder = ss.getSheetByName('SetFolder');
    if (!setFolder) {
        setFolder = ss.insertSheet('SetFolder');
        logMsg("สร้างแท็บ SetFolder เรียบร้อย");
    }
    const defaultFolderLabels = [
        ['Folder-Users', ''],
        ['Folder-Profiles', ''],
        ['Folder-Form', ''],
        ['Folder-Room', ''],
        ['Folder-Car', '']
    ];
    for (let r = 0; r < defaultFolderLabels.length; r++) {
        if (!setFolder.getRange(r + 1, 1).getValue()) {
            setFolder.getRange(r + 1, 1).setValue(defaultFolderLabels[r][0]);
        }
    }

    // 3. ตรวจสอบ/สร้างชีท Setting
    let settingTab = ss.getSheetByName('Setting');
    if (!settingTab) {
        settingTab = ss.insertSheet('Setting');
        logMsg("สร้างแท็บ Setting เรียบร้อย");
    }
    const defaultSettings = [
        ['Title', 'ระบบสำนักงานอิเล็กทรอนิกส์'],
        ['TitleEng', 'E-Smart Office'],
        ['FaviconUrl', 'https://raw.githubusercontent.com/JacketJK/image/main/uploads/icon-192.png'],
        ['AgencyName', 'สำนักงาน'],
        ['LogoSystem', 'https://raw.githubusercontent.com/JacketJK/image/main/JK-Store_Logo.png'],
        ['-', ''],
        ['RedirectUri', '']
    ];
    for (let r = 0; r < defaultSettings.length; r++) {
        if (!settingTab.getRange(r + 1, 1).getValue()) {
            settingTab.getRange(r + 1, 1).setValue(defaultSettings[r][0]);
        }
        if (!settingTab.getRange(r + 1, 2).getValue() && defaultSettings[r][1]) {
            settingTab.getRange(r + 1, 2).setValue(defaultSettings[r][1]);
        }
    }

    // 4. สแกนไฟล์และโฟลเดอร์ทั้งหมดใน driveFolder
    const foundFiles = [];
    const foundFolders = [];

    function scanFolder(parent) {
        const files = parent.getFiles();
        while (files.hasNext()) {
            const f = files.next();
            foundFiles.push({ id: f.getId(), name: f.getName(), url: f.getUrl(), mime: f.getMimeType() });
        }
        const sub = parent.getFolders();
        while (sub.hasNext()) {
            const s = sub.next();
            foundFolders.push({ id: s.getId(), name: s.getName(), url: s.getUrl() });
            scanFolder(s);
        }
    }
    scanFolder(driveFolder);
    logMsg("สแกนพบไฟล์ทั้งหมด: " + foundFiles.length + " ไฟล์, โฟลเดอร์: " + foundFolders.length + " โฟลเดอร์");

    // 5. จับคู่ SetSheet (B1:B9)
    const mainSheetUrl = `https://docs.google.com/spreadsheets/d/${ss.getId()}/edit`;
    ESMART_SETSHEET_MAPPING.forEach((item, idx) => {
        let matchedFile = null;
        for (let i = 0; i < foundFiles.length; i++) {
            const lower = foundFiles[i].name.toLowerCase();
            if (item.keywords.some(kw => lower.includes(kw.toLowerCase()))) {
                matchedFile = foundFiles[i];
                break;
            }
        }
        const row = idx + 1;
        if (matchedFile) {
            const targetUrl = `https://docs.google.com/spreadsheets/d/${matchedFile.id}/edit`;
            setSheet.getRange(row, 2).setValue(targetUrl);
            logMsg(`SetSheet [${item.key}] -> พบไฟล์: "${matchedFile.name}" (${targetUrl})`);
        } else {
            const currentVal = String(setSheet.getRange(row, 2).getValue() || '').trim();
            if (!currentVal) {
                setSheet.getRange(row, 2).setValue(mainSheetUrl);
                logMsg(`SetSheet [${item.key}] -> ใช้ไฟล์หลัก: ${mainSheetUrl}`);
            }
        }
    });

    // 6. จับคู่ SetFolder (B1:B5)
    // หากโฟลเดอร์ไหนยังไม่มี ให้สร้างขึ้นใหม่อัตโนมัติใน driveFolder
    const folderDefinitions = [
        { cell: 'B1', key: 'FolderUsers', defaultName: 'Uploads-Users', keywords: ['user', 'users', 'ผู้ใช้งาน'] },
        { cell: 'B2', key: 'FolderProfiles', defaultName: 'Uploads-Profiles', keywords: ['profile', 'profiles', 'พนักงาน'] },
        { cell: 'B3', key: 'FolderForm', defaultName: 'Uploads-Form', keywords: ['form', 'forms', 'document', 'เอกสาร'] },
        { cell: 'B4', key: 'FolderRoom', defaultName: 'Uploads-Room', keywords: ['room', 'meeting', 'ห้องประชุม'] },
        { cell: 'B5', key: 'FolderCar', defaultName: 'Uploads-Car', keywords: ['car', 'cars', 'รถ'] }
    ];

    folderDefinitions.forEach((item, idx) => {
        let matchedFolder = null;
        for (let i = 0; i < foundFolders.length; i++) {
            const lower = foundFolders[i].name.toLowerCase();
            if (item.keywords.some(kw => lower.includes(kw.toLowerCase()))) {
                matchedFolder = foundFolders[i];
                break;
            }
        }

        const row = idx + 1;
        if (!matchedFolder) {
            try {
                const newF = driveFolder.createFolder(item.defaultName);
                matchedFolder = { id: newF.getId(), name: newF.getName(), url: newF.getUrl() };
                foundFolders.push(matchedFolder);
                logMsg(`สร้างโฟลเดอร์ใหม่: "${item.defaultName}" (${matchedFolder.id})`);
            } catch (err) {
                logMsg(`ข้อผิดพลาดสร้างโฟลเดอร์ ${item.defaultName}: ` + err.message);
            }
        }

        if (matchedFolder) {
            const folderUrl = `https://drive.google.com/drive/folders/${matchedFolder.id}`;
            setFolder.getRange(row, 2).setValue(folderUrl);
            logMsg(`SetFolder [${item.key}] -> โฟลเดอร์: "${matchedFolder.name}" (${folderUrl})`);
        }
    });

    logMsg("=== การเชื่อมต่อฐานข้อมูล Google Drive สำเร็จเรียบร้อย ===");
    return {
        status: true,
        msg: "เชื่อมต่อฐานข้อมูล Google Drive สำเร็จเรียบร้อย",
        folderName: driveFolder.getName(),
        logs: logArr
    };
}

/**
 * จุดเริ่มต้นสำหรับกดรันตรงใน Google Apps Script Editor
 */
function runCloneESmartOffice() {
    const result = executeCloneESmartOffice_(CLONE_CONFIG, Session.getActiveUser().getEmail() || 'ScriptEditor');
    Logger.log(JSON.stringify(result, null, 2));
    return result;
}

const DEFAULT_MAINTENANCE_PASSCODE_ = 'ESMART2026';

function getMaintenancePasscode_() {
    try {
        const stored = PropertiesService.getScriptProperties().getProperty('ESMART_MAINTENANCE_PASSCODE');
        if (stored && String(stored).trim()) return String(stored).trim();
    } catch (e) { }
    return DEFAULT_MAINTENANCE_PASSCODE_;
}

function isMaintenanceAdminAllowed_(cleanUUID) {
    try {
        if (!cleanUUID) return false;
        if (typeof isWelfareAdminUser_ === 'function' && isWelfareAdminUser_(cleanUUID)) return true;
        if (typeof SheetUsers !== 'undefined' && SheetUsers) {
            const uSheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName('ID-Users');
            if (uSheet) {
                const rows = uSheet.getDataRange().getDisplayValues();
                const clean = s => String(s || '').trim().toLowerCase();
                const target = clean(cleanUUID);
                for (let i = 1; i < rows.length; i++) {
                    const uid = clean(rows[i][0]).replace(/^'/, '');
                    const uname = clean(rows[i][1]);
                    const pos = clean(rows[i][9]);
                    const rights = String(rows[i][13] || '').trim();
                    if (uid === target || uname === target) {
                        return rights === '1' || uname === 'admin' || pos.includes('admin') || pos.includes('แอดมิน') || pos.includes('ผู้ดูแล');
                    }
                }
            }
        }
    } catch (e) { }
    return false;
}

function verifyMaintenancePasscode(passcode, operatorUUID) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        if (!isMaintenanceAdminAllowed_(cleanOp)) {
            return safeJsonReturn({ status: false, msg: 'เฉพาะผู้ดูแลระบบ (Admin) เท่านั้นที่สามารถปลดล็อคได้' });
        }
        const inputCode = String(passcode || '').trim();
        if (!inputCode) {
            return safeJsonReturn({ status: false, msg: 'กรุณากรอกรหัสผ่านสำหรับปลดล็อค' });
        }
        if (inputCode !== getMaintenancePasscode_()) {
            return safeJsonReturn({ status: false, msg: 'รหัสผ่านปลดล็อคไม่ถูกต้อง กรุณาลองใหม่อีกครั้ง' });
        }
        return safeJsonReturn({ status: true, msg: 'ปลดล็อคพื้นที่ควบคุมฐานข้อมูลสำเร็จ' });
    } catch (error) {
        return safeJsonReturn({ status: false, msg: 'เกิดข้อผิดพลาดในการตรวจสอบรหัสผ่าน: ' + error.message });
    }
}

function updateMaintenancePasscode(currentPasscode, newPasscode, operatorUUID) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        if (!isMaintenanceAdminAllowed_(cleanOp)) {
            return safeJsonReturn({ status: false, msg: 'เฉพาะผู้ดูแลระบบ (Admin) เท่านั้นที่สามารถเปลี่ยนรหัสปลดล็อคได้' });
        }
        const cur = String(currentPasscode || '').trim();
        const next = String(newPasscode || '').trim();
        if (cur !== getMaintenancePasscode_()) {
            return safeJsonReturn({ status: false, msg: 'รหัสผ่านปลดล็อคปัจจุบันไม่ถูกต้อง' });
        }
        if (next.length < 4) {
            return safeJsonReturn({ status: false, msg: 'รหัสผ่านใหม่ต้องมีความยาวอย่างน้อย 4 ตัวอักษร' });
        }
        PropertiesService.getScriptProperties().setProperty('ESMART_MAINTENANCE_PASSCODE', next);
        try {
            if (typeof Activity !== 'undefined' && Activity) {
                Activity.appendRow([cleanOp, new Date(), 'เปลี่ยนรหัสปลดล็อคระบบโคลนและรีเซ็ตฐานข้อมูล']);
            }
        } catch (ae) { }
        return safeJsonReturn({ status: true, msg: 'เปลี่ยนรหัสผ่านปลดล็อคเรียบร้อยแล้ว' });
    } catch (error) {
        return safeJsonReturn({ status: false, msg: 'ไม่สามารถเปลี่ยนรหัสผ่านได้: ' + error.message });
    }
}

/**
 * Endpoint สำหรับเรียกใช้งานจากหน้าเว็บ E-Smart Office (Settings -> ชีทฐานข้อมูล)
 */
function cloneESmartOfficeFromUI(payload, operatorUUID) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        if (!isMaintenanceAdminAllowed_(cleanOp)) {
            return safeJsonReturn({ status: false, msg: 'เฉพาะผู้ดูแลระบบ (Admin/HR) เท่านั้นที่สามารถโคลนระบบได้' });
        }
        payload = payload || {};
        const inputCode = String(payload.passcode || '').trim();
        if (!inputCode || inputCode !== getMaintenancePasscode_()) {
            return safeJsonReturn({ status: false, msg: 'พื้นที่นี้ถูกล็อคอยู่ หรือรหัสปลดล็อคไม่ถูกต้อง กรุณาปลดล็อคก่อนดำเนินการ' });
        }
        const opts = {
            SOURCE_FOLDER_ID: extractDriveIdFromInput_(payload.sourceFolderId || '') || CLONE_CONFIG.SOURCE_FOLDER_ID,
            DESTINATION_FOLDER_ID: extractDriveIdFromInput_(payload.destFolderId || ''),
            MAIN_FILE_NAME: String(payload.mainFileName || '').trim(),
            NEW_AGENCY_NAME: String(payload.newAgencyName || '').trim(),
            COPY_EXTERNAL_RESOURCES: payload.copyExternal !== false,
            REPORT_SHEET_NAME: String(payload.reportName || CLONE_CONFIG.REPORT_SHEET_NAME).trim()
        };
        return safeJsonReturn(executeCloneESmartOffice_(opts, cleanOp));
    } catch (error) {
        return safeJsonReturn({ status: false, msg: 'เกิดข้อผิดพลาดในการโคลนระบบ: ' + error.message });
    }
}

function extractDriveIdFromInput_(val) {
    const str = String(val || '').trim();
    if (!str) return '';
    const mFolder = str.match(/\/folders\/([a-zA-Z0-9_-]{15,})/);
    if (mFolder) return mFolder[1];
    const mFile = str.match(/\/d\/([a-zA-Z0-9_-]{15,})/);
    if (mFile) return mFile[1];
    const mId = str.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
    if (mId) return mId[1];
    return str;
}

function executeCloneESmartOffice_(options, operatorRef) {
    try {
        const now = new Date();
        const tsLabel = Utilities.formatDate(now, 'Asia/Bangkok', 'yyyyMMdd_HHmm');

        // 1. ระบุโฟลเดอร์ต้นทาง (Source Folder)
        let sourceFolder = null;
        if (options.SOURCE_FOLDER_ID) {
            sourceFolder = DriveApp.getFolderById(options.SOURCE_FOLDER_ID);
        } else {
            const ss = typeof getMainSpreadsheet === 'function' ? getMainSpreadsheet() : SpreadsheetApp.getActiveSpreadsheet();
            if (!ss) return { status: false, msg: 'ไม่พบ Spreadsheet หลัก' };
            const activeFile = DriveApp.getFileById(ss.getId());
            const parents = activeFile.getParents();
            if (parents.hasNext()) {
                sourceFolder = parents.next();
            } else {
                return { status: false, msg: 'ไม่พบโฟลเดอร์ต้นทาง กรุณาระบุ Source Folder ID' };
            }
        }

        // 2. ระบุหรือสร้างโฟลเดอร์ปลายทาง (Destination Folder)
        let destFolder = null;
        if (options.DESTINATION_FOLDER_ID) {
            destFolder = DriveApp.getFolderById(options.DESTINATION_FOLDER_ID);
        } else {
            const folderTitle = options.NEW_AGENCY_NAME
                ? `E-Smart Office - ${options.NEW_AGENCY_NAME} (${tsLabel})`
                : `${sourceFolder.getName()} [Clone_${tsLabel}]`;
            destFolder = DriveApp.getRootFolder().createFolder(folderTitle);
        }

        if (sourceFolder.getId() === destFolder.getId()) {
            return { status: false, msg: 'โฟลเดอร์ต้นทางและปลายทางต้องไม่ใช่โฟลเดอร์เดียวกัน (ป้องกันการคัดลอกวนซ้ำ)' };
        }

        Logger.log('1. เริ่มการคัดลอกโครงสร้างทั้งหมดจาก: ' + sourceFolder.getName() + ' -> ' + destFolder.getName());
        const idMap = {};
        const inventoryRows = [];
        const stats = { foldersCopied: 0, filesCopied: 0, sheetsMapped: 0, foldersMapped: 0, externalCopied: 0 };

        idMap[sourceFolder.getId()] = {
            newId: destFolder.getId(),
            newUrl: destFolder.getUrl(),
            name: destFolder.getName(),
            type: 'Folder'
        };

        recursiveCopyWithMap_(sourceFolder, destFolder, idMap, inventoryRows, stats, destFolder.getId());

        Logger.log('2. เริ่มการทำ Auto-Mapping ลิงก์ SetSheet และ SetFolder ลงในไฟล์หลัก...');
        const mapResult = autoMapESmartOfficeUrls_(destFolder, idMap, options, inventoryRows, stats);

        Logger.log('3. สร้าง Sheet สรุปรายการ Inventory Report...');
        const reportInfo = createCloneInventoryReport_(destFolder, inventoryRows, mapResult.mappingRows, mapResult.mainFileInfo, options.REPORT_SHEET_NAME || 'Full_Inventory_Report');

        if (typeof Activity !== 'undefined' && Activity && operatorRef) {
            try {
                Activity.appendRow([
                    operatorRef,
                    now,
                    `โคลนระบบ E-Smart Office ไปยัง "${destFolder.getName()}" (${stats.filesCopied} ไฟล์, ${stats.foldersCopied} โฟลเดอร์)`
                ]);
            } catch (ae) { }
        }

        Logger.log('เสร็จสิ้นภารกิจโคลนระบบ E-Smart Office ทุกขั้นตอน!');
        return {
            status: true,
            msg: `โคลนระบบและ Auto-Mapping สำเร็จ! คัดลอก ${stats.foldersCopied} โฟลเดอร์, ${stats.filesCopied} ไฟล์ (Mapping ชีท ${stats.sheetsMapped}/9, โฟลเดอร์ ${stats.foldersMapped}/5)`,
            destFolderId: destFolder.getId(),
            destFolderName: destFolder.getName(),
            destFolderUrl: destFolder.getUrl(),
            mainFileId: mapResult.mainFileInfo ? mapResult.mainFileInfo.id : '',
            mainFileName: mapResult.mainFileInfo ? mapResult.mainFileInfo.name : '',
            mainFileUrl: mapResult.mainFileInfo ? mapResult.mainFileInfo.url : '',
            reportFileId: reportInfo.id,
            reportFileName: reportInfo.name,
            reportFileUrl: reportInfo.url,
            stats: stats,
            mappingRows: mapResult.mappingRows
        };
    } catch (error) {
        Logger.log('Clone Error: ' + error.message);
        return { status: false, msg: 'เกิดข้อผิดพลาด: ' + error.message };
    }
}

function recursiveCopyWithMap_(source, target, idMap, inventoryRows, stats, guardDestId) {
    // 1. คัดลอกไฟล์ทั้งหมดในโฟลเดอร์ปัจจุบัน
    const files = source.getFiles();
    while (files.hasNext()) {
        const file = files.next();
        try {
            const copied = file.makeCopy(file.getName(), target);
            const oldId = file.getId();
            const newId = copied.getId();
            const newUrl = copied.getUrl();
            idMap[oldId] = {
                newId: newId,
                newUrl: newUrl,
                name: copied.getName(),
                mimeType: copied.getMimeType(),
                type: 'File'
            };
            inventoryRows.push(['File', copied.getName(), oldId, newId, newUrl, target.getName()]);
            stats.filesCopied++;
        } catch (fe) {
            Logger.log('Skip file ' + file.getName() + ': ' + fe.message);
        }
    }

    // 2. คัดลอกโฟลเดอร์ย่อยทั้งหมดแบบ Recursive
    const subFolders = source.getFolders();
    while (subFolders.hasNext()) {
        const sub = subFolders.next();
        if (sub.getId() === guardDestId) continue; // ป้องกัน Infinite recursion หากปลายทางซ้อนอยู่ในต้นทาง
        const newSub = target.createFolder(sub.getName());
        const oldId = sub.getId();
        const newId = newSub.getId();
        const newUrl = newSub.getUrl();
        idMap[oldId] = {
            newId: newId,
            newUrl: newUrl,
            name: newSub.getName(),
            type: 'Folder'
        };
        inventoryRows.push(['Folder', newSub.getName(), oldId, newId, newUrl, target.getName()]);
        stats.foldersCopied++;
        recursiveCopyWithMap_(sub, newSub, idMap, inventoryRows, stats, guardDestId);
    }
}

function findClonedMainSpreadsheet_(destFolder, mainFileName) {
    // 1. ค้นหาตามชื่อไฟล์หลักที่กำหนด
    if (mainFileName) {
        const byName = destFolder.searchFiles('title contains "' + mainFileName.replace(/"/g, '\\"') + '" and mimeType = "application/vnd.google-apps.spreadsheet"');
        if (byName.hasNext()) {
            const f = byName.next();
            return { id: f.getId(), name: f.getName(), url: f.getUrl() };
        }
    }

    // 2. ตรวจจับอัตโนมัติ: หาไฟล์ Google Sheets ที่มีแท็บ SetSheet และ SetFolder
    const candidates = [];
    function scanSheets(folder) {
        const files = folder.getFilesByType(MimeType.GOOGLE_SHEETS);
        while (files.hasNext()) {
            candidates.push(files.next());
        }
        const subs = folder.getFolders();
        while (subs.hasNext()) {
            scanSheets(subs.next());
        }
    }
    scanSheets(destFolder);

    for (let i = 0; i < candidates.length; i++) {
        try {
            const ss = SpreadsheetApp.openById(candidates[i].getId());
            if (ss.getSheetByName('SetSheet') && ss.getSheetByName('SetFolder')) {
                return { id: candidates[i].getId(), name: candidates[i].getName(), url: candidates[i].getUrl() };
            }
        } catch (e) { }
    }
    return null;
}

function findInIdMapByKeywords_(idMap, expectedType, keywords) {
    const keys = Object.keys(idMap);
    for (let k = 0; k < keys.length; k++) {
        const entry = idMap[keys[k]];
        if (!entry || entry.type !== expectedType) continue;
        const lowerName = String(entry.name || '').toLowerCase();
        for (let j = 0; j < keywords.length; j++) {
            if (lowerName.includes(String(keywords[j]).toLowerCase())) {
                return entry;
            }
        }
    }
    return null;
}

function autoMapESmartOfficeUrls_(destFolder, idMap, options, inventoryRows, stats) {
    const mappingRows = [];
    const mainFileInfo = findClonedMainSpreadsheet_(destFolder, options.MAIN_FILE_NAME);
    if (!mainFileInfo) {
        Logger.log('ไม่พบไฟล์หลักที่มีชีท SetSheet และ SetFolder ในโฟลเดอร์ปลายทาง');
        return { mainFileInfo: null, mappingRows: mappingRows };
    }

    const ss = SpreadsheetApp.openById(mainFileInfo.id);
    const setSheetTab = ss.getSheetByName('SetSheet');
    const setFolderTab = ss.getSheetByName('SetFolder');
    const settingTab = ss.getSheetByName('Setting');

    // อัปเดตชื่อหน่วยงานใหม่ใน Setting!B4 (ถ้าระบุ)
    if (settingTab && options.NEW_AGENCY_NAME) {
        settingTab.getRange('B4').setValue(options.NEW_AGENCY_NAME);
        mappingRows.push(['Setting', 'B4', 'AgencyName', '-', '-', options.NEW_AGENCY_NAME, 'อัปเดตชื่อหน่วยงานใหม่']);
    }

    // เตรียมโฟลเดอร์ย่อยสำหรับทรัพยากรภายนอก (ถ้ามีไฟล์ที่ไม่ได้อยู่ในโฟลเดอร์ต้นทาง)
    let extSheetsFolder = null;
    let extDriveFolder = null;

    // A. Auto-Map SetSheet!B1:B9 (9 ฐานข้อมูล Google Sheets)
    if (setSheetTab) {
        ESMART_SETSHEET_MAPPING.forEach(item => {
            const oldVal = String(setSheetTab.getRange(item.cell).getDisplayValue() || '').trim();
            const oldId = extractDriveIdFromInput_(oldVal);
            let mapped = oldId && idMap[oldId] ? idMap[oldId] : null;
            let statusNote = 'Mapped จาก ID ตรงกัน';

            // กรณีฐานข้อมูลเดิมอยู่นอกโฟลเดอร์ต้นทาง -> คัดลอกตามมาให้ครบอัตโนมัติ
            if (!mapped && oldId && options.COPY_EXTERNAL_RESOURCES) {
                try {
                    const origFile = DriveApp.getFileById(oldId);
                    if (!extSheetsFolder) extSheetsFolder = destFolder.createFolder('Database-Sheets');
                    const copied = origFile.makeCopy(origFile.getName(), extSheetsFolder);
                    mapped = { newId: copied.getId(), newUrl: copied.getUrl(), name: copied.getName(), type: 'File' };
                    idMap[oldId] = mapped;
                    inventoryRows.push(['File', copied.getName(), oldId, copied.getId(), copied.getUrl(), extSheetsFolder.getName()]);
                    stats.filesCopied++;
                    stats.externalCopied++;
                    statusNote = 'คัดลอกชีทภายนอก + Mapped สำเร็จ';
                } catch (ce) {
                    Logger.log('External sheet copy skip (' + item.key + '): ' + ce.message);
                }
            }

            // Fallback ค้นหาจากชื่อไฟล์ใน idMap
            if (!mapped) {
                mapped = findInIdMapByKeywords_(idMap, 'File', item.keywords);
                if (mapped) statusNote = 'Mapped จากชื่อไฟล์ที่ใกล้เคียง';
            }

            if (mapped) {
                const cleanSheetUrl = `https://docs.google.com/spreadsheets/d/${mapped.newId}/edit`;
                setSheetTab.getRange(item.cell).setValue(cleanSheetUrl);
                stats.sheetsMapped++;
                mappingRows.push(['SetSheet', item.cell, item.key, oldId || '-', mapped.newId, cleanSheetUrl, statusNote]);
                Logger.log(`Mapped SetSheet!${item.cell} (${item.key}) -> ${cleanSheetUrl}`);
            } else {
                mappingRows.push(['SetSheet', item.cell, item.key, oldId || '-', '-', oldVal || '-', 'ไม่พบไฟล์ต้นฉบับ (ข้าม)']);
            }
        });
    }

    // B. Auto-Map SetFolder!B1:B5 (5 โฟลเดอร์จัดเก็บไฟล์บน Google Drive)
    if (setFolderTab) {
        ESMART_SETFOLDER_MAPPING.forEach(item => {
            const oldVal = String(setFolderTab.getRange(item.cell).getDisplayValue() || '').trim();
            const oldId = extractDriveIdFromInput_(oldVal);
            let mapped = oldId && idMap[oldId] ? idMap[oldId] : null;
            let statusNote = 'Mapped จาก ID ตรงกัน';

            // กรณีโฟลเดอร์เดิมอยู่นอกโฟลเดอร์ต้นทาง -> สร้างโฟลเดอร์ใหม่ในปลายทางพร้อมเชื่อมให้ทันที
            if (!mapped && options.COPY_EXTERNAL_RESOURCES) {
                let folderName = item.key;
                if (oldId) {
                    try { folderName = DriveApp.getFolderById(oldId).getName(); } catch (e) { }
                }
                const byKw = findInIdMapByKeywords_(idMap, 'Folder', item.keywords);
                if (byKw) {
                    mapped = byKw;
                    statusNote = 'Mapped จากชื่อโฟลเดอร์ที่ใกล้เคียง';
                } else {
                    if (!extDriveFolder) extDriveFolder = destFolder.createFolder('Storage-Folders');
                    const createdF = extDriveFolder.createFolder(folderName);
                    mapped = { newId: createdF.getId(), newUrl: createdF.getUrl(), name: createdF.getName(), type: 'Folder' };
                    if (oldId) idMap[oldId] = mapped;
                    inventoryRows.push(['Folder', createdF.getName(), oldId || '-', createdF.getId(), createdF.getUrl(), extDriveFolder.getName()]);
                    stats.foldersCopied++;
                    stats.externalCopied++;
                    statusNote = 'สร้างโฟลเดอร์ใหม่ + Mapped สำเร็จ';
                }
            }

            if (mapped) {
                // รูปแบบ URL ต้องเป็น https://drive.google.com/drive/folders/<ID> เพื่อให้ doGet.js split('/')[5] อ่าน ID ได้แม่นยำ 100%
                const cleanFolderUrl = `https://drive.google.com/drive/folders/${mapped.newId}`;
                setFolderTab.getRange(item.cell).setValue(cleanFolderUrl);
                stats.foldersMapped++;
                mappingRows.push(['SetFolder', item.cell, item.key, oldId || '-', mapped.newId, cleanFolderUrl, statusNote]);
                Logger.log(`Mapped SetFolder!${item.cell} (${item.key}) -> ${cleanFolderUrl}`);
            } else {
                mappingRows.push(['SetFolder', item.cell, item.key, oldId || '-', '-', oldVal || '-', 'ไม่พบโฟลเดอร์ (ข้าม)']);
            }
        });
    }

    return { mainFileInfo: mainFileInfo, mappingRows: mappingRows };
}

function createCloneInventoryReport_(destFolder, inventoryRows, mappingRows, mainFileInfo, reportBaseName) {
    const ts = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd_HHmm');
    const reportName = `${reportBaseName}_${ts}`;
    const ss = SpreadsheetApp.create(reportName);

    // Tab 1: Mapping Summary
    const mapSheet = ss.getActiveSheet();
    mapSheet.setName('Mapping_Summary');
    mapSheet.appendRow(['TargetTab', 'Cell', 'KeyName', 'OldID', 'NewID', 'NewURL', 'Status']);
    mapSheet.getRange(1, 1, 1, 7).setFontWeight('bold').setBackground('#cfe2f3');
    mapSheet.setFrozenRows(1);
    if (mappingRows && mappingRows.length > 0) {
        mapSheet.getRange(2, 1, mappingRows.length, 7).setValues(mappingRows);
    }
    if (mainFileInfo) {
        mapSheet.appendRow(['MAIN_FILE', '-', mainFileInfo.name, '-', mainFileInfo.id, mainFileInfo.url, 'ไฟล์หลักที่อัปเดต Mapping แล้ว']);
    }

    // Tab 2: Full Inventory
    const invSheet = ss.insertSheet('Full_Inventory');
    invSheet.appendRow(['Type', 'Name', 'OldID', 'NewID', 'Link', 'ParentFolder']);
    invSheet.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#d9ead3');
    invSheet.setFrozenRows(1);
    if (inventoryRows && inventoryRows.length > 0) {
        invSheet.getRange(2, 1, inventoryRows.length, 6).setValues(inventoryRows);
    }

    // ย้ายไฟล์รายงานเข้าไปไว้ในโฟลเดอร์ปลายทาง (ใช้ moveTo แทน addFile/removeFile ที่เลิกใช้แล้ว)
    const reportFile = DriveApp.getFileById(ss.getId());
    reportFile.moveTo(destFolder);

    return {
        id: ss.getId(),
        name: reportName,
        url: ss.getUrl()
    };
}

// ==============================================================
// FACTORY RESET SYSTEM DATA (KEEP ONLY ADMIN & ESSENTIAL CONFIG)
// ==============================================================

function clearSheetKeepHeader_(sheet, headerRows) {
    const keepTop = headerRows || 1;
    if (!sheet) return 0;
    const lastRow = sheet.getLastRow();
    if (lastRow <= keepTop) return 0;
    const removed = lastRow - keepTop;
    sheet.deleteRows(keepTop + 1, removed);
    return removed;
}

function filterSheetKeepAdminUUIDs_(sheet, adminUuidSet, uuidColIdx) {
    if (!sheet) return 0;
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow <= 1 || lastCol < 1) return 0;

    const allValues = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    const header = allValues[0];
    const keptRows = [];
    let removed = 0;

    for (let i = 1; i < allValues.length; i++) {
        const uid = String(allValues[i][uuidColIdx || 0] || '').replace(/^'/, '').trim();
        if (uid && adminUuidSet[uid]) {
            keptRows.push(allValues[i]);
        } else {
            removed++;
        }
    }

    if (removed > 0) {
        sheet.deleteRows(2, lastRow - 1);
        if (keptRows.length > 0) {
            sheet.getRange(2, 1, keptRows.length, lastCol).setValues(keptRows);
        }
    }
    return removed;
}

function resetSystemDataKeepAdmin(payload, operatorUUID) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        if (!isMaintenanceAdminAllowed_(cleanOp)) {
            return safeJsonReturn({ status: false, msg: 'เฉพาะผู้ดูแลระบบ (Admin) เท่านั้นที่สามารถรีเซ็ตข้อมูลระบบได้' });
        }
        payload = payload || {};
        const inputCode = String(payload.passcode || '').trim();
        const isPasscodeValid = inputCode && inputCode === getMaintenancePasscode_();
        const isVerifiedAdminConfirmed = isMaintenanceAdminAllowed_(cleanOp) && String(payload.confirmPhrase || '').trim().toUpperCase() === 'RESET';
        if (!isPasscodeValid && !isVerifiedAdminConfirmed) {
            return safeJsonReturn({ status: false, msg: 'พื้นที่นี้ถูกล็อคอยู่ หรือไม่มีสิทธิ์เข้าถึง' });
        }
        if (String(payload.confirmPhrase || '').trim().toUpperCase() !== 'RESET') {
            return safeJsonReturn({ status: false, msg: 'กรุณาพิมพ์คำว่า RESET เพื่อยืนยันการรีเซ็ตข้อมูลทั้งหมด' });
        }

        const clearDriveFiles = !!payload.clearDriveFiles;
        const stats = {
            adminAccountsKept: 0,
            tabsCleared: 0,
            rowsRemoved: 0,
            tabsPreserved: 0,
            driveFilesTrashed: 0,
            details: []
        };

        const adminUuidSet = {};
        const adminAvatarUrls = {};

        // 1. SheetUsers: Preserve ONLY Admin account(s) in ID-Users; clear operational tabs
        if (typeof SheetUsers !== 'undefined' && SheetUsers) {
            const ssUsers = SpreadsheetApp.openByUrl(SheetUsers);
            const idUsersSheet = ssUsers.getSheetByName('ID-Users');
            if (idUsersSheet) {
                const lastRow = idUsersSheet.getLastRow();
                const lastCol = idUsersSheet.getLastColumn();
                if (lastRow > 1 && lastCol > 0) {
                    const values = idUsersSheet.getRange(1, 1, lastRow, lastCol).getValues();
                    const adminRows = [];
                    for (let i = 1; i < values.length; i++) {
                        const row = values[i];
                        const uid = String(row[0] || '').replace(/^'/, '').trim();
                        const uname = String(row[1] || '').trim().toLowerCase();
                        const pos = String(row[9] || '').toLowerCase();
                        const rights = String(row[13] || '').trim();
                        const isAdminRow = (
                            rights === '1' ||
                            uname === 'admin' ||
                            pos.includes('admin') ||
                            pos.includes('แอดมิน') ||
                            pos.includes('ผู้ดูแลระบบ') ||
                            (cleanOp && (uid === cleanOp || uname === cleanOp.toLowerCase()))
                        );
                        if (isAdminRow) {
                            adminRows.push(row);
                            if (uid) adminUuidSet[uid] = true;
                            if (row[12]) adminAvatarUrls[String(row[12]).trim()] = true;
                        }
                    }
                    // Failsafe: never leave ID-Users empty
                    if (adminRows.length === 0 && values.length > 1) {
                        adminRows.push(values[1]);
                        const fallbackUid = String(values[1][0] || '').replace(/^'/, '').trim();
                        if (fallbackUid) adminUuidSet[fallbackUid] = true;
                    }
                    const removedUsers = (values.length - 1) - adminRows.length;
                    if (removedUsers > 0) {
                        idUsersSheet.deleteRows(2, lastRow - 1);
                        idUsersSheet.getRange(2, 1, adminRows.length, lastCol).setValues(adminRows);
                        stats.rowsRemoved += removedUsers;
                    }
                    stats.adminAccountsKept = adminRows.length;
                    stats.tabsCleared++;
                    stats.details.push(`ID-Users: คงไว้เฉพาะ Admin ${adminRows.length} บัญชี (ลบผู้ใช้ทั่วไป ${removedUsers} รายการ)`);
                }
            }

            ssUsers.getSheets().forEach(s => {
                const name = s.getName();
                if (name === 'ID-Users') return;
                const removed = (name === 'Salary-Table')
                    ? filterSheetKeepAdminUUIDs_(s, adminUuidSet, 0)
                    : clearSheetKeepHeader_(s, 1);
                stats.tabsCleared++;
                stats.rowsRemoved += removed;
                if (removed > 0) stats.details.push(`${name}: ล้าง ${removed} แถว`);
            });
        }

        // 2. SheetProfile: Keep only Admin profile rows, delete all other employee profiles
        if (typeof SheetProfile !== 'undefined' && SheetProfile) {
            try {
                const ssProfile = SpreadsheetApp.openByUrl(SheetProfile);
                ssProfile.getSheets().forEach(s => {
                    const removed = filterSheetKeepAdminUUIDs_(s, adminUuidSet, 0);
                    stats.tabsCleared++;
                    stats.rowsRemoved += removed;
                    if (removed > 0) stats.details.push(`Profile/${s.getName()}: ล้าง ${removed} แถว`);
                });

                // Ensure every remaining admin has valid rows across all SheetProfile tabs
                Object.keys(adminUuidSet).forEach(aUid => {
                    if (aUid && typeof ensureProfileSecurityRows_ === 'function') {
                        ensureProfileSecurityRows_(aUid);
                    }
                });
            } catch (e) { Logger.log('Reset SheetProfile warning: ' + e.message); }
        }

        // 3. SheetSetting: PRESERVE all master lookup & system setup tabs; clear only transactional Notices
        if (typeof SheetSetting !== 'undefined' && SheetSetting) {
            try {
                const ssSetting = SpreadsheetApp.openByUrl(SheetSetting);
                const clearableInSetting = ['Notices', 'Notice-Acks', 'Notice-Votes'];
                ssSetting.getSheets().forEach(s => {
                    const name = s.getName();
                    if (clearableInSetting.includes(name)) {
                        const removed = clearSheetKeepHeader_(s, 1);
                        stats.tabsCleared++;
                        stats.rowsRemoved += removed;
                        if (removed > 0) stats.details.push(`Setting/${name}: ล้าง ${removed} แถว`);
                    } else {
                        stats.tabsPreserved++;
                    }
                });
            } catch (e) { Logger.log('Reset SheetSetting warning: ' + e.message); }
        }

        // 4. SheetRequest: Preserve Welfare-Settings & Role-Permissions; clear all request/notification/warning tabs
        if (typeof SheetRequest !== 'undefined' && SheetRequest) {
            try {
                const ssReq = SpreadsheetApp.openByUrl(SheetRequest);
                const preserveInReq = ['Welfare-Settings', 'Role-Permissions', 'Config-System'];
                ssReq.getSheets().forEach(s => {
                    const name = s.getName();
                    if (preserveInReq.includes(name)) {
                        stats.tabsPreserved++;
                    } else {
                        const removed = clearSheetKeepHeader_(s, 1);
                        stats.tabsCleared++;
                        stats.rowsRemoved += removed;
                        if (removed > 0) stats.details.push(`Request/${name}: ล้าง ${removed} แถว`);
                    }
                });
            } catch (e) { Logger.log('Reset SheetRequest warning: ' + e.message); }
        }

        // 5. SheetForm, SheetLog, SheetEvaluate: Clear all operational data rows (keep headers)
        [
            { label: 'Form', url: typeof SheetForm !== 'undefined' ? SheetForm : '' },
            { label: 'Log', url: typeof SheetLog !== 'undefined' ? SheetLog : '' },
            { label: 'Evaluate', url: typeof SheetEvaluate !== 'undefined' ? SheetEvaluate : '' }
        ].forEach(entry => {
            if (!entry.url) return;
            try {
                const ss = SpreadsheetApp.openByUrl(entry.url);
                ss.getSheets().forEach(s => {
                    const removed = clearSheetKeepHeader_(s, 1);
                    stats.tabsCleared++;
                    stats.rowsRemoved += removed;
                    if (removed > 0) stats.details.push(`${entry.label}/${s.getName()}: ล้าง ${removed} แถว`);
                });
            } catch (e) { Logger.log('Reset ' + entry.label + ' warning: ' + e.message); }
        });

        // 6. SheetRoom: Preserve MeetingRoom master list; clear RoomBookings
        if (typeof SheetRoom !== 'undefined' && SheetRoom) {
            try {
                const ssRoom = SpreadsheetApp.openByUrl(SheetRoom);
                ssRoom.getSheets().forEach(s => {
                    const name = s.getName();
                    if (name === 'MeetingRoom' || name === 'Meeting-Rooms') {
                        stats.tabsPreserved++;
                    } else {
                        const removed = clearSheetKeepHeader_(s, 1);
                        stats.tabsCleared++;
                        stats.rowsRemoved += removed;
                        if (removed > 0) stats.details.push(`Room/${name}: ล้าง ${removed} แถว`);
                    }
                });
            } catch (e) { Logger.log('Reset SheetRoom warning: ' + e.message); }
        }

        // 7. SheetCar: Preserve Car master list; clear CarBookings
        if (typeof SheetCar !== 'undefined' && SheetCar) {
            try {
                const ssCar = SpreadsheetApp.openByUrl(SheetCar);
                ssCar.getSheets().forEach(s => {
                    const name = s.getName();
                    if (name === 'Car' || name === 'Company-Cars') {
                        stats.tabsPreserved++;
                    } else {
                        const removed = clearSheetKeepHeader_(s, 1);
                        stats.tabsCleared++;
                        stats.rowsRemoved += removed;
                        if (removed > 0) stats.details.push(`Car/${name}: ล้าง ${removed} แถว`);
                    }
                });
            } catch (e) { Logger.log('Reset SheetCar warning: ' + e.message); }
        }

        // 8. Optional: Move uploaded files in employee/form folders to Trash if explicitly requested
        if (clearDriveFiles) {
            const folderIds = [
                typeof FolderProfiles !== 'undefined' ? FolderProfiles : '',
                typeof FolderForm !== 'undefined' ? FolderForm : ''
            ].filter(Boolean);
            folderIds.forEach(fid => {
                try {
                    const folder = DriveApp.getFolderById(fid);
                    const files = folder.getFiles();
                    while (files.hasNext()) {
                        const f = files.next();
                        const fUrl = f.getUrl();
                        if (adminAvatarUrls[fUrl]) continue;
                        f.setTrashed(true);
                        stats.driveFilesTrashed++;
                    }
                } catch (fe) { Logger.log('Clear Drive folder warning: ' + fe.message); }
            });
        }

        // 9. Preserve Main Spreadsheet core tabs (Setting, SetSheet, SetFolder, Config-System, Role-Permissions)
        stats.tabsPreserved += 5;

        // 10. Write fresh audit log
        try {
            if (typeof Activity !== 'undefined' && Activity) {
                Activity.appendRow([
                    cleanOp,
                    new Date(),
                    `รีเซ็ตข้อมูลระบบทั้งหมด (คงไว้เฉพาะ Admin ${stats.adminAccountsKept} บัญชี และโครงสร้างหลัก, ล้างข้อมูล ${stats.rowsRemoved} แถว)`
                ]);
            }
        } catch (ae) { }

        return safeJsonReturn({
            status: true,
            msg: `รีเซ็ตข้อมูลระบบสำเร็จ! คงไว้เฉพาะ Admin ${stats.adminAccountsKept} บัญชี และข้อมูลตั้งค่าหลัก (ล้างข้อมูล ${stats.rowsRemoved} แถว จาก ${stats.tabsCleared} ชีท)`,
            stats: stats
        });
    } catch (error) {
        Logger.log('resetSystemDataKeepAdmin error: ' + error.message);
        return safeJsonReturn({ status: false, msg: 'เกิดข้อผิดพลาดระหว่างรีเซ็ตข้อมูล: ' + error.message });
    }
}
