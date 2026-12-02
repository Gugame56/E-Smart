function getDropdownSelect(sheetName) {
    if (!sheetName) return [];
    const sheet = SpreadsheetApp.openByUrl(SheetSetting).getSheetByName(sheetName);
    if (!sheet) return [];
    const lastRow = sheet.getLastRow();
    if (lastRow < 3) return [];
    var data = sheet.getRange("A3:B" + lastRow).getValues();

    data = data.filter(function(row) {
        return row[1] !== '';
    });

    return data;   
};

function getDropdownOnData(sheetName) {
    if (!sheetName) return {};
    const sheet = SpreadsheetApp.openByUrl(SheetSetting).getSheetByName(sheetName);
    if (!sheet) return {};
    const lastRow = sheet.getLastRow();
    if (lastRow < 3) return {};
    const data = sheet.getRange('C3:D' + lastRow).getValues();
    const obj = {};

    data.forEach(([colA, colB]) => {
        if (!colA) return;
        if (!obj[colA]) {
            obj[colA] = [];
        }
        obj[colA].push(colB);
    });

    return obj;
};

function getDataHoliday() {
    const sheet = SpreadsheetApp.openByUrl(SheetSetting).getSheetByName('Holiday');
    var data = sheet.getRange("A3:B" + sheet.getLastRow()).getDisplayValues();

    data = data.filter(function(row) {
        return row[1] !== '';
    });

    return data;   
};

function addUsers_newregistor(obj) {
    const sheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");

    const checkID = sheet.getRange('B2:B' + sheet.getLastRow()).getValues().flat();
    const checkEmail = sheet.getRange('L2:L' + sheet.getLastRow()).getValues().flat();
    const folder = DriveApp.getFolderById(FolderUsers);

    if (checkID.includes(obj.registor_data_1) || checkEmail.includes(obj.registor_data_10)) {
        return { success: false, message: "ข้อมูลนี้มีอยู่ในระบบแล้ว" };
    }

    const UUID = generateUUID();
    const password = sendCodePassword(obj, UUID);

    let profile_Url = "";
    if (obj.registor_data_11 && obj.registor_data_11.base64) {
        const blob = Utilities.newBlob(Utilities.base64Decode(obj.registor_data_11.base64), obj.registor_data_11.type, obj.registor_data_11.name);
        const file = folder.createFile(blob);
        const profile = file.getId();
        profile_Url = "https://lh3.googleusercontent.com/d/" + profile;
    }

    const rowData = [UUID, obj.registor_data_1, "'" + password, obj.registor_data_2, obj.registor_data_3, obj.registor_data_4, obj.registor_data_5, obj.registor_data_6, obj.registor_data_7, obj.registor_data_8, "'" +  obj.registor_data_9, obj.registor_data_10,  profile_Url, obj.registor_data_12, , ,false];

    sheet.appendRow(rowData);
    ensureProfileSecurityRows_(UUID);
    if (typeof Activity !== 'undefined' && Activity) {
        Activity.appendRow([UUID, new Date(), `ลงทะเบียนผู้ใช้งานใหม่: ${obj.registor_data_2 || ''}${obj.registor_data_3 || ''} ${obj.registor_data_4 || ''}`]);
    }

    return { success: true, UUID: UUID, object: obj};
};

// Ensure the user's UUID exists in every Data Security Sheet tab so profile data can be loaded/saved
const PROFILE_SECURITY_TABS_ = [
    'FormResponses',
    'DocumentResponses',
    'EmploymentHistory',
    'InformationResponses',
    'SalaryResponses',
    'SocialSecurityResponses',
    'AddressResponses'
];

function ensureProfileSheetUuidRow(UUID, sheetName) {
    const cleanUid = String(UUID || '').replace(/^'/, '').trim();
    const targetTab = String(sheetName || '').trim();
    if (!cleanUid || !targetTab || typeof SheetProfile === 'undefined' || !SheetProfile) {
        return { status: false, added: false };
    }
    try {
        const sh = getProfileSheet(targetTab, ['UUID', 'Timestamp', 'JSON Data']);
        if (!sh) return { status: false, added: false };
        const last = sh.getLastRow();
        const ids = last > 1
            ? sh.getRange(2, 1, last - 1, 1).getDisplayValues().map(r => String(r[0] || '').replace(/^'/, '').trim())
            : [];
        if (ids.indexOf(cleanUid) === -1) {
            sh.appendRow([cleanUid, new Date(), '']);
            return { status: true, added: true, sheetName: targetTab, uuid: cleanUid };
        }
        return { status: true, added: false, sheetName: targetTab, uuid: cleanUid };
    } catch (e) {
        Logger.log('ensureProfileSheetUuidRow error (' + targetTab + '): ' + e.message);
        return { status: false, added: false, msg: e.message };
    }
}

function ensureProfileSecurityRows_(UUID) {
    const cleanUid = String(UUID || '').replace(/^'/, '').trim();
    if (!cleanUid || typeof SheetProfile === 'undefined' || !SheetProfile) return 0;
    let added = 0;
    try {
        PROFILE_SECURITY_TABS_.forEach(name => {
            const res = ensureProfileSheetUuidRow(cleanUid, name);
            if (res && res.added) added++;
        });
    } catch (e) {
        Logger.log('ensureProfileSecurityRows_ error: ' + e.message);
    }
    return added;
}

function confirmRegistor(UUID) {
    const sheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
    const checkID = sheet.getRange('A2:C' + sheet.getLastRow()).getValues();

    ensureProfileSecurityRows_(UUID);

    for (let i = checkID.length - 1; i >= 0; i--) {
        const UUIDValue = checkID[i][0];
        if (UUIDValue === UUID) {
            sheet.getRange(i + 2, 17).setValue(true);
            if (typeof Activity !== 'undefined' && Activity) {
                Activity.appendRow([UUID, new Date(), 'ยืนยันการลงทะเบียนเข้าใช้งานระบบ']);
            }
            return checkID[i]; 
        }
    } 

    return false;  
};

function loginCheckUser(username, password, userIpAddress, userAgent) {
    const sheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users"); 
    const data = sheet.getDataRange().getValues();
    const browserInfo = userAgent.match(/(Chrome|Safari|Firefox|Edge|Opera)\/[\d.]+/);
    const osInfo = userAgent.match(/(Windows NT|Windows|Linux|Mac OS|iOS|Android) [\d.]+/);
        
    for (let i = 1; i < data.length; i++) { 
        if (data[i][1].toLowerCase() === username.toLowerCase() && data[i][2] === password && data[i][16] == true) {
            const user = {
                UUID: data[i][0],
                Username: data[i][1],
                Prefix: data[i][3],
                FirstName: data[i][4],
                Surname: data[i][5],
                FullName: data[i][3] + data[i][4] + " " + data[i][5],
                Unique: data[i][6],
                Bureau: data[i][7],
                WorkGroup: data[i][8],
                JobPosition: data[i][9],
                TelephoneNumber: data[i][10],
                EMail: data[i][11],
                Profile: data[i][12],
                UsageRights: data[i][13],
                TokenLine: data[i][14],
                PIN: data[i][15],
                Status: data[i][16],
            };

            ensureProfileSecurityRows_(user.UUID);
            const logSheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("Log");
            logSheet.appendRow(["'" + user.UUID, userIpAddress, browserInfo + " " + osInfo, new Date(), "Login"]);
            if (typeof Activity !== 'undefined' && Activity) {
                Activity.appendRow([user.UUID, new Date(), 'เข้าสู่ระบบ (Login)']);
            }

            return user;
        } else if (data[i][16] == false) {
            return 'ชื่อผู้ใช้งานนี้ยังไม่ได้ยืนยันการลงทะเบียน';
        }   
    } 
    
    return 'ชื่อผู้ใช้งานหรือรหัสผ่านไม่ถูกต้อง';
}; 

function checkUpdateUser(UUID) {
    const sheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users"); 
    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) { 
        if (data[i][0].toLowerCase() === UUID.toLowerCase()) {
            const user = {
                UUID: data[i][0],
                Username: data[i][1],
                Prefix: data[i][3],
                FirstName: data[i][4],
                Surname: data[i][5],
                FullName: data[i][3] + data[i][4] + " " + data[i][5],
                Unique: data[i][6],
                Bureau: data[i][7],
                WorkGroup: data[i][8],
                JobPosition: data[i][9],
                TelephoneNumber: data[i][10],
                EMail: data[i][11],
                Profile: data[i][12],
                UsageRights: data[i][13],
                TokenLine: data[i][14],
                PIN: data[i][15],
                Status: data[i][16],
                NickName: data[i][17],
                DataWorkStart: data[i][18],
                WorkShift: data[i][19],
            };

            return user;
        }
    }
};

function checkEmailReset(EMail) {
    const sheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
    const checkEMail = sheet.getRange('L2:L' + sheet.getLastRow()).getValues().flat();

    if (checkEMail.includes(EMail)) {
        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([EMail, new Date(), 'ขอรีเซ็ตรหัสผ่านด้วยอีเมล ' + EMail]);
        }
        return true;
    }

    return false;
};

function confirmOtp(Email) {
    const sheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
    const lastRow = sheet.getLastRow();
    const data = sheet.getRange('A2:L' + lastRow).getValues();

    for (let i = 0; i < data.length; i++) {
        if (data[i][11] === Email) {
            if (typeof Activity !== 'undefined' && Activity) {
                Activity.appendRow([data[i][0], new Date(), 'ยืนยันรหัส OTP สำหรับรีเซ็ตรหัสผ่าน']);
            }
            return [data[i][0], data[i][1]];  
        }
    }

    return false;  
};

function resetPasswordSuccess(obj) {
    const sheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
    const lastRow = sheet.getLastRow();
    const data = sheet.getRange('A2:B' + lastRow).getValues();

    for (let i = 0; i < data.length; i++) {
        const uuid = data[i][0];
        const username = data[i][1];
        if (uuid === obj.UUID && username === obj.Username) {  
            sheet.getRange(i + 2, 3).setValue("'" + obj.NewPassword);
            if (typeof Activity !== 'undefined' && Activity) {
                Activity.appendRow([uuid, new Date(), 'เปลี่ยนรหัสผ่านสำเร็จ']);
            }
            break; 
        }
    }

    return obj;
};

function searchDataStatusFollow(username) {
    const sheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
    const data = sheet.getDataRange().getValues();

    for (let i = 0; i < data.length; i++) {
        const usernameID = data[i][1];
        if (usernameID === username) {
            return data[i];
        }
    }

    return false;
};

function maskIdCardForPublic_(rawId) {
    const clean = String(rawId || '').replace(/^'/, '').trim();
    const digits = clean.replace(/\D/g, '');
    if (digits.length === 13) {
        return digits.slice(0, 1) + '-xxxx-xxxxx-' + digits.slice(10, 12) + '-' + digits.slice(12);
    }
    if (clean.length > 4) {
        return clean.slice(0, 2) + '***' + clean.slice(-2);
    }
    return clean ? '***' : '-';
}

function maskEmailForPublic_(rawEmail) {
    const em = String(rawEmail || '').trim();
    const at = em.indexOf('@');
    if (at <= 0) return '-';
    const name = em.slice(0, at);
    const domain = em.slice(at);
    const show = name.length <= 2 ? name.slice(0, 1) : name.slice(0, 2);
    return show + '***' + domain;
}

function maskPhoneForPublic_(rawPhone) {
    const digits = String(rawPhone || '').replace(/\D/g, '');
    if (digits.length >= 9) {
        return digits.slice(0, 3) + '-xxx-' + digits.slice(-4);
    }
    return digits ? '***' : '-';
}

function getOrgRosterMetaForLogin() {
    try {
        const sheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
        const rows = sheet ? sheet.getDataRange().getDisplayValues() : [];
        const deptsSet = {};
        let totalCount = 0;
        for (let i = 1; i < rows.length; i++) {
            const r = rows[i];
            if (!String(r[0] || '').trim() && !String(r[1] || '').trim()) continue;
            totalCount++;
            const bureau = String(r[7] || '').trim();
            if (bureau) deptsSet[bureau] = true;
        }
        return {
            status: true,
            agencyName: typeof AgencyName !== 'undefined' ? String(AgencyName || 'หน่วยงาน') : 'หน่วยงาน',
            totalMembers: totalCount,
            departments: Object.keys(deptsSet).sort()
        };
    } catch (e) {
        return { status: false, agencyName: 'หน่วยงาน', totalMembers: 0, departments: [], msg: e.message };
    }
}

function searchOrgDirectoryForRegistration(query, deptFilter) {
    try {
        const rawQuery = String(query || '').trim();
        const dept = String(deptFilter || '').trim();
        if (!rawQuery && !dept) {
            return { status: false, msg: 'กรุณาระบุชื่อ-นามสกุล เลขบัตรประชาชน หรืออีเมลเพื่อตรวจสอบรายชื่อ', results: [] };
        }
        if (rawQuery && rawQuery.length < 2) {
            return { status: false, msg: 'กรุณากรอกคำค้นหาอย่างน้อย 2 ตัวอักษร', results: [] };
        }

        const qLower = rawQuery.toLowerCase();
        const qDigits = rawQuery.replace(/\D/g, '');
        const sheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
        if (!sheet) {
            return { status: false, msg: 'ไม่พบฐานข้อมูลรายชื่อบุคลากร (ID-Users)', results: [] };
        }
        const rows = sheet.getDataRange().getValues();
        const results = [];

        for (let i = 1; i < rows.length; i++) {
            const r = rows[i];
            const uuid = String(r[0] || '').replace(/^'/, '').trim();
            const username = String(r[1] || '').replace(/^'/, '').trim();
            const password = String(r[2] || '').replace(/^'/, '').trim();
            const prefix = String(r[3] || '').trim();
            const firstName = String(r[4] || '').trim();
            const surname = String(r[5] || '').trim();
            const empType = String(r[6] || '').trim();
            const bureau = String(r[7] || '').trim();
            const workGroup = String(r[8] || '').trim();
            const position = String(r[9] || '').trim();
            const phone = String(r[10] || '').replace(/^'/, '').trim();
            const email = String(r[11] || '').trim();
            const rights = String(r[13] || '').trim();
            const isActive = (r[16] === true || String(r[16]).toLowerCase() === 'true');

            if (!uuid && !username && !firstName) continue;
            if (dept && bureau !== dept) continue;

            const fullName = (prefix + firstName + ' ' + surname).trim();
            const nameNoPrefix = (firstName + ' ' + surname).trim();
            const userDigits = username.replace(/\D/g, '');

            let matched = !rawQuery;
            if (rawQuery) {
                if (
                    fullName.toLowerCase().indexOf(qLower) !== -1 ||
                    nameNoPrefix.toLowerCase().indexOf(qLower) !== -1 ||
                    firstName.toLowerCase().indexOf(qLower) !== -1 ||
                    surname.toLowerCase().indexOf(qLower) !== -1 ||
                    username.toLowerCase() === qLower ||
                    email.toLowerCase() === qLower ||
                    (qDigits.length >= 6 && userDigits && userDigits.indexOf(qDigits) !== -1)
                ) {
                    matched = true;
                }
            }

            if (matched) {
                const hasPassword = password.length >= 4;
                const accountState = (isActive && hasPassword) ? 'ACTIVE' : 'PENDING_ACTIVATION';
                results.push({
                    uuid: uuid,
                    fullName: fullName || username,
                    empType: empType || 'บุคลากรในหน่วยงาน',
                    bureau: bureau || '-',
                    workGroup: workGroup || '-',
                    position: position || '-',
                    rights: rights || '5',
                    maskedId: maskIdCardForPublic_(username),
                    maskedEmail: maskEmailForPublic_(email),
                    maskedPhone: maskPhoneForPublic_(phone),
                    hasEmail: !!email,
                    hasPassword: hasPassword,
                    isActive: isActive,
                    accountState: accountState
                });
                if (results.length >= 15) break;
            }
        }

        return {
            status: true,
            query: rawQuery,
            totalFound: results.length,
            results: results
        };
    } catch (error) {
        return { status: false, msg: 'เกิดข้อผิดพลาดในการตรวจสอบรายชื่อ: ' + error.message, results: [] };
    }
}

function activatePersonalAccountFromRoster(payload) {
    try {
        payload = payload || {};
        const targetUuid = String(payload.uuid || '').replace(/^'/, '').trim();
        const verifyInput = String(payload.verifyValue || '').trim();
        const newPassword = String(payload.newPassword || '').trim();
        const customEmail = String(payload.email || '').trim();

        if (!targetUuid) {
            return { status: false, msg: 'ไม่พบรหัสอ้างอิงบุคลากร กรุณาค้นหารายชื่อใหม่อีกครั้ง' };
        }
        if (!verifyInput) {
            return { status: false, msg: 'กรุณากรอกเลขประจำตัวประชาชน 13 หลัก หรืออีเมลที่ลงทะเบียนไว้เพื่อยืนยันตัวตน' };
        }
        if (newPassword.length < 6) {
            return { status: false, msg: 'รหัสผ่านต้องมีความยาวอย่างน้อย 6 ตัวอักษร' };
        }

        const sheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
        if (!sheet) {
            return { status: false, msg: 'ไม่พบชีตฐานข้อมูลผู้ใช้งาน (ID-Users)' };
        }
        const rows = sheet.getDataRange().getValues();
        let rowIdx = -1;
        for (let i = 1; i < rows.length; i++) {
            const rUuid = String(rows[i][0] || '').replace(/^'/, '').trim();
            if (rUuid === targetUuid) {
                rowIdx = i + 1;
                break;
            }
        }
        if (rowIdx === -1) {
            return { status: false, msg: 'ไม่พบรายชื่อนี้ในฐานข้อมูลหน่วยงาน' };
        }

        const r = rows[rowIdx - 1];
        const storedUsername = String(r[1] || '').replace(/^'/, '').trim();
        const storedDigits = storedUsername.replace(/\D/g, '');
        const storedEmail = String(r[11] || '').trim().toLowerCase();
        const inputDigits = verifyInput.replace(/\D/g, '');
        const inputLower = verifyInput.toLowerCase();

        const idMatched = (storedUsername && storedUsername.toLowerCase() === inputLower) ||
            (storedDigits.length >= 6 && inputDigits.length >= 6 && storedDigits === inputDigits);
        const emailMatched = storedEmail && storedEmail === inputLower;

        if (!idMatched && !emailMatched) {
            return { status: false, msg: 'เลขประจำตัวประชาชนหรืออีเมลไม่ตรงกับข้อมูลในระบบหน่วยงาน กรุณาตรวจสอบอีกครั้ง' };
        }

        // Update password, optional email (if empty), and activate status
        sheet.getRange(rowIdx, 3).setValue("'" + newPassword);
        if (!storedEmail && customEmail) {
            sheet.getRange(rowIdx, 12).setValue(customEmail);
        }
        sheet.getRange(rowIdx, 17).setValue(true);

        // Ensure initial rows in SheetProfile exist across all Data Security tabs
        ensureProfileSecurityRows_(targetUuid);

        const fullName = (String(r[3] || '') + String(r[4] || '') + ' ' + String(r[5] || '')).trim();
        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([targetUuid, new Date(), 'ยืนยันตัวตนจากรายชื่อหน่วยงานและสร้างผู้ใช้งานส่วนบุคคล: ' + fullName]);
        }

        return {
            status: true,
            msg: 'สร้างและเปิดใช้งานบัญชีผู้ใช้งานส่วนบุคคลสำเร็จแล้ว สามารถเข้าสู่ระบบได้ทันที',
            username: storedUsername,
            fullName: fullName
        };
    } catch (error) {
        return { status: false, msg: 'เกิดข้อผิดพลาดในการสร้างบัญชี: ' + error.message };
    }
}

function checkLogoutSystem(username, userIpAddress, userAgent) {
    const logSheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("Log");
    const browserInfo = userAgent.match(/(Chrome|Safari|Firefox|Edge|Opera)\/[\d.]+/);
    const osInfo = userAgent.match(/(Windows NT|Windows|Linux|Mac OS|iOS|Android|iPhone) [\d.]+/);
  
    logSheet.appendRow(["'" + username, userIpAddress, browserInfo + " " + osInfo, new Date(), "Logout"]);
    if (typeof Activity !== 'undefined' && Activity) {
        Activity.appendRow([username, new Date(), 'ออกจากระบบ (Logout)']);
    }
};

function getProfileSheet(sheetName, defaultHeaders) {
    try {
        const ss = SpreadsheetApp.openByUrl(SheetProfile);
        let s = ss.getSheetByName(sheetName);
        if (!s) {
            s = ss.insertSheet(sheetName);
            if (defaultHeaders && defaultHeaders.length) {
                s.appendRow(defaultHeaders);
            }
        }
        return s;
    } catch (e) {
        Logger.log('getProfileSheet error: ' + e.message);
        return null;
    }
};

function saveFormDataToSheet(UUID, data) {
    try {
        const sheetUser = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
        const sheet = getProfileSheet("FormResponses", ["UUID", "UpdatedAt", "Data"]);
        const jsonData = JSON.stringify(data);
        const values = sheet.getDataRange().getValues();

        const rowIndex = values.findIndex(row => String(row[0]).trim() === String(UUID).trim());

        if (rowIndex !== -1) {
            const targetRow = rowIndex + 1;
            sheet.getRange(targetRow, 2, 1, 2).setValues([[new Date(), jsonData]]);
        } else {
            sheet.appendRow([UUID, new Date(), jsonData]);
        }

        // Accurately update user row in ID-Users
        if (sheetUser && data.general) {
            const userRows = sheetUser.getDataRange().getValues();
            const userRowIndex = userRows.findIndex(row => String(row[0]).trim() === String(UUID).trim());
            if (userRowIndex !== -1) {
                const uRow = userRowIndex + 1;
                sheetUser.getRange(uRow, 4, 1, 3).setValues([[data.general.prefix || '', data.general.firstName || '', data.general.lastName || '']]);
                if (data.general.citizenID) sheetUser.getRange(uRow, 7).setValue([data.general.citizenID]);
                if (data.general.nickname) sheetUser.getRange(uRow, 18).setValue([data.general.nickname]);
            }
        }

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, new Date(), 'แก้ไขข้อมูลส่วนตัว']);
        }
        return { status: true, msg: 'บันทึกข้อมูลส่วนตัวสำเร็จ' };
    } catch (e) {
        Logger.log('Error in saveFormDataToSheet: ' + e.message);
        return { status: false, msg: e.message };
    }
};

function getFormDataFromSheet(UUID, sheetName) {
    try {
        const sheet = getProfileSheet(sheetName, ["UUID", "UpdatedAt", "Data"]);
        if (!sheet) return null;
        const data = sheet.getDataRange().getValues();
        const cleanUid = String(UUID || '').replace(/^'/, '').trim();
        const targetRow = data.find(row => String(row[0]).replace(/^'/, '').trim() === cleanUid);

        // Auto-heal: UUID missing in this Data Security tab -> add it so the profile can load & save
        if (!targetRow) {
            if (cleanUid) {
                sheet.appendRow([cleanUid, new Date(), '']);
                Logger.log('getFormDataFromSheet: added missing UUID ' + cleanUid + ' to ' + sheetName);
            }
            return {};
        }

        if (targetRow[2]) {
            const jsonData = targetRow[2];
            try {
                return typeof jsonData === 'string' && jsonData.trim() ? JSON.parse(jsonData) : jsonData;
            } catch (e) {
                return {};
            }
        }
        return {};
    } catch (e) {
        Logger.log('Error in getFormDataFromSheet: ' + e.message);
        return null;
    }
};

function saveFormSalaryToSheet(UUID, data) {
    try {
        const sheetUser = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("Salary-Table");
        const sheet = getProfileSheet("SalaryResponses", ["UUID", "UpdatedAt", "Data"]);
        const jsonData = JSON.stringify(data);
        const values = sheet.getDataRange().getValues();

        const rowIndex = values.findIndex(row => String(row[0]).trim() === String(UUID).trim());

        if (rowIndex !== -1) {
            const targetRow = rowIndex + 1;
            sheet.getRange(targetRow, 2, 1, 2).setValues([[new Date(), jsonData]]);
        } else {
            sheet.appendRow([UUID, new Date(), jsonData]);
        }

        if (sheetUser && data.salary) {
            sheetUser.appendRow([UUID, new Date(), data.salary.salaryAmount || '', data.salary.effectiveDate || '', data.salary.reasonAdjustment || '']);
        }

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, new Date(), 'แก้ไขข้อมูลเงินเดือน']);
        }
        return { status: true, msg: 'บันทึกข้อมูลเงินเดือนสำเร็จ' };
    } catch (e) {
        Logger.log('Error in saveFormSalaryToSheet: ' + e.message);
        return { status: false, msg: e.message };
    }
};

function saveFormSocialSecurityToSheet(UUID, data) {
    try {
        const sheet = getProfileSheet("SocialSecurityResponses", ["UUID", "UpdatedAt", "Data"]);
        const jsonData = JSON.stringify(data);
        const values = sheet.getDataRange().getValues();

        const rowIndex = values.findIndex(row => String(row[0]).trim() === String(UUID).trim());

        if (rowIndex !== -1) {
            const targetRow = rowIndex + 1;
            sheet.getRange(targetRow, 2, 1, 2).setValues([[new Date(), jsonData]]);
        } else {
            sheet.appendRow([UUID, new Date(), jsonData]);
        }

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, new Date(), 'แก้ไขข้อมูลประกันสังคม']);
        }
        return { status: true, msg: 'บันทึกข้อมูลประกันสังคมสำเร็จ' };
    } catch (e) {
        Logger.log('Error in saveFormSocialSecurityToSheet: ' + e.message);
        return { status: false, msg: e.message };
    }
};

function formatThaiDateTimeStr(dateObj) {
    if (!dateObj) return '-';
    const d = new Date(dateObj);
    if (isNaN(d.getTime())) return String(dateObj);
    const day = String(d.getDate()).padStart(2, '0');
    const month = String(d.getMonth() + 1).padStart(2, '0');
    const bYear = d.getFullYear() > 2400 ? d.getFullYear() : (d.getFullYear() + 543);
    const hours = String(d.getHours()).padStart(2, '0');
    const mins = String(d.getMinutes()).padStart(2, '0');
    return `${day}/${month}/${bYear} ${hours}:${mins}`;
}

function logEmploymentHistory(UUID, operatorUUID, category, beforeVal, afterVal, effectiveDate) {
    try {
        const sheet = getProfileSheet("EmploymentHistory", ["UUID", "Timestamp", "OperatorUUID", "Category", "BeforeChange", "AfterChange", "EffectiveDate"]);
        if (!sheet) return;
        const now = formatThaiDateTimeStr(new Date());
        sheet.appendRow([String(UUID).trim(), now, String(operatorUUID || UUID).trim(), category || 'กะการทำงาน', String(beforeVal || '-'), String(afterVal || '-'), String(effectiveDate || '-')]);
    } catch (e) {
        Logger.log('Error in logEmploymentHistory: ' + e.message);
    }
}

function getEmploymentHistory(UUID) {
    try {
        if (!UUID) return [];
        const cleanUUID = String(UUID).trim().toLowerCase();

        // 1. User directory map for resolving operator details
        const sheetUser = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
        const userRows = sheetUser ? sheetUser.getDataRange().getDisplayValues() : [];
        const userMap = {};
        for (let i = 1; i < userRows.length; i++) {
            const r = userRows[i];
            const uId = String(r[0] || '').trim().toLowerCase();
            const uName = String(r[1] || '').trim().toLowerCase();
            const fName = `${r[3] || ''}${r[4] || ''} ${r[5] || ''}`.trim() || r[1] || 'ผู้ใช้งาน';
            const role = r[9] || r[6] || (r[13] === '1' ? 'เจ้าของบริษัท / แอดมิน' : 'พนักงาน');
            const item = {
                fullName: fName,
                email: r[11] || '',
                role: role,
                profile: r[12] || 'https://cdn.jsdelivr.net/gh/JacketJK/image/nonuser.png'
            };
            if (uId) userMap[uId] = item;
            if (uName) userMap[uName] = item;
        }

        // 2. Read EmploymentHistory sheet in SheetProfile
        const sheet = getProfileSheet("EmploymentHistory", ["UUID", "Timestamp", "OperatorUUID", "Category", "BeforeChange", "AfterChange", "EffectiveDate"]);
        const historyRows = sheet ? sheet.getDataRange().getDisplayValues() : [];

        const results = [];
        for (let i = 1; i < historyRows.length; i++) {
            const row = historyRows[i];
            if (String(row[0] || '').trim().toLowerCase() === cleanUUID) {
                const opId = String(row[2] || '').trim().toLowerCase();
                const operator = userMap[opId] || {
                    fullName: row[2] || 'ผู้ดูแลระบบ',
                    email: '',
                    role: 'ผู้ดำเนินการ',
                    profile: 'https://cdn.jsdelivr.net/gh/JacketJK/image/nonuser.png'
                };

                results.push({
                    timestamp: row[1] || '',
                    operator: operator,
                    category: row[3] || 'กะการทำงาน',
                    before: row[4] || '-',
                    after: row[5] || '-',
                    effectiveDate: row[6] || '-'
                });
            }
        }

        if (results.length > 0) {
            return results.reverse();
        }

        // 3. Fallback: Generate real baseline record from actual system data
        const infoData = getFormDataFromSheet(UUID, 'InformationResponses');
        let targetRowUser = null;
        for (let i = 1; i < userRows.length; i++) {
            if (String(userRows[i][0] || '').trim().toLowerCase() === cleanUUID || String(userRows[i][1] || '').trim().toLowerCase() === cleanUUID) {
                targetRowUser = userRows[i];
                break;
            }
        }

        const startDate = (infoData && infoData.dateEmployment && infoData.dateEmployment.startDate) || (targetRowUser ? targetRowUser[18] : '') || '';
        const workShift = (infoData && infoData.employment && infoData.employment.workShift) || (targetRowUser ? targetRowUser[19] : '') || '';
        const position = (infoData && infoData.information && infoData.information.position) || (targetRowUser ? targetRowUser[9] : '') || '';
        const department = (infoData && infoData.information && infoData.information.department) || (targetRowUser ? (targetRowUser[8] || targetRowUser[7]) : '') || '';

        // Find system admin or supervisor as the operator
        let adminOperator = null;
        for (let i = 1; i < userRows.length; i++) {
            if (userRows[i][13] === '1') {
                const r = userRows[i];
                adminOperator = {
                    fullName: `${r[3] || ''}${r[4] || ''} ${r[5] || ''}`.trim() || r[1],
                    email: r[11] || '',
                    role: r[9] || 'ผู้ดูแลระบบ',
                    profile: r[12] || 'https://cdn.jsdelivr.net/gh/JacketJK/image/nonuser.png'
                };
                break;
            }
        }
        if (!adminOperator) {
            adminOperator = userMap[cleanUUID] || {
                fullName: 'ผู้ดูแลระบบ',
                email: '',
                role: 'ผู้ดูแลระบบ',
                profile: 'https://cdn.jsdelivr.net/gh/JacketJK/image/nonuser.png'
            };
        }

        if (startDate || position || workShift) {
            const desc = [];
            if (position) desc.push(`ตำแหน่ง: ${position}`);
            if (workShift) desc.push(`กะ: ${workShift}`);
            if (department) desc.push(`แผนก: ${department}`);

            results.push({
                timestamp: startDate ? `${startDate} 08:30` : formatThaiDateTimeStr(new Date()),
                operator: adminOperator,
                category: 'เริ่มต้นการจ้างงาน',
                before: '-',
                after: desc.join(' | ') || 'บันทึกข้อมูลการทำงาน',
                effectiveDate: startDate || '-'
            });
        }

        return results;
    } catch (e) {
        Logger.log('Error in getEmploymentHistory: ' + e.message);
        return [];
    }
}

function saveFormInformationToSheet(UUID, data, operatorUUID) {
    try {
        const cleanUUID = String(UUID).trim();
        const opId = operatorUUID || cleanUUID;
        const sheetUser = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
        const sheet = getProfileSheet("InformationResponses", ["UUID", "UpdatedAt", "Data"]);
        const jsonData = JSON.stringify(data);
        const values = sheet.getDataRange().getValues();

        const rowIndex = values.findIndex(row => String(row[0]).trim() === cleanUUID);

        let oldData = null;
        if (rowIndex !== -1) {
            const oldJson = values[rowIndex][2];
            try { oldData = typeof oldJson === 'string' ? JSON.parse(oldJson) : oldJson; } catch(e){}
            const targetRow = rowIndex + 1;
            sheet.getRange(targetRow, 2, 1, 2).setValues([[new Date(), jsonData]]);
        } else {
            sheet.appendRow([cleanUUID, new Date(), jsonData]);
        }

        // Accurately update user row in ID-Users
        if (sheetUser) {
            const userRows = sheetUser.getDataRange().getValues();
            const userRowIndex = userRows.findIndex(row => String(row[0]).trim().toLowerCase() === cleanUUID.toLowerCase() || String(row[1]).trim().toLowerCase() === cleanUUID.toLowerCase());
            if (userRowIndex !== -1) {
                const uRow = userRowIndex + 1;
                if (data.information && (data.information.department || data.information.bureau)) {
                    sheetUser.getRange(uRow, 8).setValue([data.information.department || data.information.bureau]);
                    sheetUser.getRange(uRow, 9).setValue([data.information.department || data.information.workGroup || '']);
                }
                if (data.information && data.information.position) sheetUser.getRange(uRow, 10).setValue([data.information.position]);
                if (data.dateEmployment && data.dateEmployment.startDate) sheetUser.getRange(uRow, 19).setValue(["'" + data.dateEmployment.startDate]);
                if (data.employment && data.employment.workShift) sheetUser.getRange(uRow, 20).setValue([data.employment.workShift]);
            }
        }

        // Audit log in EmploymentHistory
        const effDate = (data.dateEmployment && data.dateEmployment.startDate) || Utilities.formatDate(new Date(), "GMT+7", "dd/MM/yyyy");
        if (oldData) {
            if (oldData.employment?.workShift !== data.employment?.workShift && data.employment?.workShift) {
                logEmploymentHistory(cleanUUID, opId, 'กะการทำงาน', oldData.employment?.workShift || '-', data.employment?.workShift || '-', effDate);
            }
            const oldPos = `${oldData.information?.department || ''} ${oldData.information?.position || ''}`.trim();
            const newPos = `${data.information?.department || ''} ${data.information?.position || ''}`.trim();
            if (oldPos !== newPos && newPos) {
                logEmploymentHistory(cleanUUID, opId, 'ตำแหน่งและแผนก', oldPos || '-', newPos, effDate);
            }
            if (oldData.employment?.employmentStatus !== data.employment?.employmentStatus && data.employment?.employmentStatus) {
                logEmploymentHistory(cleanUUID, opId, 'สถานะการจ้าง', oldData.employment?.employmentStatus || '-', data.employment?.employmentStatus || '-', effDate);
            }
        } else {
            const initialSummary = `ตำแหน่ง: ${data.information?.position || '-'} | กะ: ${data.employment?.workShift || '-'}`;
            logEmploymentHistory(cleanUUID, opId, 'เริ่มต้นการจ้างงาน', '-', initialSummary, effDate);
        }

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([cleanUUID, new Date(), 'แก้ไขข้อมูลการทำงาน']);
        }
        return { status: true, msg: 'บันทึกข้อมูลการทำงานสำเร็จ' };
    } catch (e) {
        Logger.log('Error in saveFormInformationToSheet: ' + e.message);
        return { status: false, msg: e.message };
    }
};

function saveFormAddressToSheet(UUID, data) {
    try {
        const sheetUser = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
        const sheet = getProfileSheet("AddressResponses", ["UUID", "UpdatedAt", "Data"]);
        const jsonData = JSON.stringify(data);
        const values = sheet.getDataRange().getValues();

        const rowIndex = values.findIndex(row => String(row[0]).trim() === String(UUID).trim());

        if (rowIndex !== -1) {
            const targetRow = rowIndex + 1;
            sheet.getRange(targetRow, 2, 1, 2).setValues([[new Date(), jsonData]]);
        } else {
            sheet.appendRow([UUID, new Date(), jsonData]);
        }

        // Accurately update user row in ID-Users
        if (sheetUser && data.contactInformation) {
            const userRows = sheetUser.getDataRange().getValues();
            const userRowIndex = userRows.findIndex(row => String(row[0]).trim() === String(UUID).trim());
            if (userRowIndex !== -1) {
                const uRow = userRowIndex + 1;
                sheetUser.getRange(uRow, 11, 1, 2).setValues([[data.contactInformation.numberphone || '', data.contactInformation.email || '']]);
            }
        }

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, new Date(), 'แก้ไขข้อมูลการติดต่อและที่อยู่']);
        }
        return { status: true, msg: 'บันทึกข้อมูลการติดต่อและที่อยู่สำเร็จ' };
    } catch (e) {
        Logger.log('Error in saveFormAddressToSheet: ' + e.message);
        return { status: false, msg: e.message };
    }
};

function saveAdminEditUserData(UUID, payload, adminUUID) {
    try {
        if (!UUID) return { success: false, status: false, msg: 'ไม่พบรหัสผู้ใช้งาน (UUID)' };

        // 1. Save to SheetProfile FormResponses
        if (payload && payload.formData) {
            saveFormDataToSheet(UUID, payload.formData);
        }

        // 2. Save to SheetProfile InformationResponses
        if (payload && payload.informationData) {
            saveFormInformationToSheet(UUID, payload.informationData, adminUUID);
        }

        // 3. Save to SheetProfile SalaryResponses
        if (payload && payload.salaryData) {
            saveFormSalaryToSheet(UUID, payload.salaryData);
        }

        // 4. Save to SheetProfile SocialSecurityResponses
        if (payload && payload.socialSecurityData) {
            saveFormSocialSecurityToSheet(UUID, payload.socialSecurityData);
        }

        // 5. Save to SheetProfile AddressResponses
        if (payload && payload.addressData) {
            saveFormAddressToSheet(UUID, payload.addressData);
        }

        // 6. Direct sync to ID-Users sheet to ensure immediate consistency
        const sheetUser = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
        if (sheetUser) {
            const userRows = sheetUser.getDataRange().getValues();
            const userRowIndex = userRows.findIndex(row => String(row[0]).trim().toLowerCase() === String(UUID).trim().toLowerCase() || String(row[1]).trim().toLowerCase() === String(UUID).trim().toLowerCase());
            if (userRowIndex !== -1) {
                const uRow = userRowIndex + 1;
                if (payload.formData && payload.formData.general) {
                    const g = payload.formData.general;
                    if (g.prefix) sheetUser.getRange(uRow, 4).setValue(g.prefix);
                    if (g.firstName) sheetUser.getRange(uRow, 5).setValue(g.firstName);
                    if (g.lastName) sheetUser.getRange(uRow, 6).setValue(g.lastName);
                    if (g.citizenID) sheetUser.getRange(uRow, 7).setValue("'" + g.citizenID);
                    if (g.nickname) sheetUser.getRange(uRow, 18).setValue(g.nickname);
                }
                if (payload.informationData) {
                    const info = payload.informationData.information;
                    const emp = payload.informationData.employment;
                    const dEmp = payload.informationData.dateEmployment;
                    if (info && info.department) sheetUser.getRange(uRow, 9).setValue(info.department);
                    if (info && info.position) sheetUser.getRange(uRow, 10).setValue(info.position);
                    if (dEmp && dEmp.startDate) sheetUser.getRange(uRow, 19).setValue("'" + dEmp.startDate);
                    if (emp && emp.workShift) sheetUser.getRange(uRow, 20).setValue(emp.workShift);
                }
                if (payload.addressData && payload.addressData.contactInformation) {
                    const c = payload.addressData.contactInformation;
                    if (c.numberphone) sheetUser.getRange(uRow, 11).setValue("'" + c.numberphone);
                    if (c.email) sheetUser.getRange(uRow, 12).setValue(c.email);
                }
                if (payload.profileImage) {
                    sheetUser.getRange(uRow, 13).setValue(payload.profileImage);
                }
            }
        }

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, new Date(), 'แก้ไขข้อมูลผู้ใช้งานโดยผู้ดูแลระบบ']);
        }

        return { success: true, status: true, msg: 'บันทึกข้อมูลพนักงานเรียบร้อยแล้ว' };
    } catch (e) {
        Logger.log('Error in saveAdminEditUserData: ' + e.message);
        return { success: false, status: false, msg: e.message };
    }
};

function updateUserProfileImage(UUID, imageUrl) {
    try {
        const sheetUser = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
        if (sheetUser) {
            const userRows = sheetUser.getDataRange().getValues();
            const userRowIndex = userRows.findIndex(row => String(row[0]).trim() === String(UUID).trim());
            if (userRowIndex !== -1) {
                const uRow = userRowIndex + 1;
                sheetUser.getRange(uRow, 13).setValue([imageUrl]);
            }
        }
        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, new Date(), 'เปลี่ยนรูปโปรไฟล์']);
        }
        return { status: true, msg: 'อัปเดตรูปโปรไฟล์สำเร็จ', imageUrl: imageUrl };
    } catch (e) {
        return { status: false, msg: e.message };
    }
};

function addPinUser(UUID, pin) {
    const sheetUser = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
    const uuidColumn = sheetUser.getRange(1, 1, sheetUser.getLastRow(), 1).getValues();

    const rowIndex = uuidColumn.findIndex(row => row[0] === UUID);

    if (rowIndex !== -1) {
        const targetRow = rowIndex + 1;
        sheetUser.getRange(targetRow, 16, 1, 1).setValue("'" + pin);
        Activity.appendRow([UUID, new Date(), 'เปลี่ยนรหัส PIN']);
    };

    return pin;
};

function checkPasswordToPin(UUID, Password) {
    const sheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
    const uuidColumn = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues();
    const data = sheet.getDataRange().getValues();

    const rowIndex = uuidColumn.findIndex(row => row[0] === UUID);
    if (rowIndex !== -1) {
        const targetRow = rowIndex;
        if (data[targetRow][2] === Password) {
            return true;
        } else {
            return false;
        }
    };
};

function updatePassword(UUID, Password) {
    const sheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
    const uuidColumn = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues();
    const rowIndex = uuidColumn.findIndex(row => row[0] === UUID);

    if (rowIndex !== -1) {
        const targetRow = rowIndex + 1;
        sheet.getRange(targetRow, 3, 1, 1).setValue("'" + Password);
        Activity.appendRow([UUID, new Date(), 'เปลี่ยนรหัสผ่าน']);
        return true;
    };
};

function addFamilyFunction(UUID, data) {
    const sheet = SpreadsheetApp.openByUrl(SheetProfile).getSheetByName("FamilyResponses");
    const jsonData = JSON.stringify(data);
    const id = generateUUID();

    const rowData = [id, UUID, jsonData, new Date()];
    sheet.appendRow(rowData);
    Activity.appendRow([UUID, new Date(), 'เพิ่มข้อมูลครอบครัว']);

    return true;
};

function editFamilyFunction(id, data, UUID) {
    try {
        const sheet = SpreadsheetApp.openByUrl(SheetProfile).getSheetByName("FamilyResponses");
        const values = sheet.getDataRange().getValues();
        const rowIndex = values.findIndex(row => row[0] === id);

        if (rowIndex === -1) {
            return false;
        }

        const jsonData = JSON.stringify(data);
        const timestamp = new Date();
        sheet.getRange(rowIndex + 1, 3, 1, 2).setValues([[jsonData, timestamp]]);

        Activity.appendRow([UUID, timestamp, 'แก้ไขข้อมูลครอบครัว']);

        return true;
    } catch (error) {
        return false;
    }
};

function deleteFamilyFunction(key, UUID) {
    try {
        const sheet = SpreadsheetApp.openByUrl(SheetProfile).getSheetByName("FamilyResponses");
        const values = sheet.getDataRange().getValues();
        const rowIndex = values.findIndex(row => row[0] === key);

        if (rowIndex === -1) {
            return false;
        }

        sheet.deleteRow(rowIndex + 1);
        const timestamp = new Date();

        Activity.appendRow([UUID, timestamp, 'ลบข้อมูลครอบครัว']);

        return true;
    } catch (error) {
        return false;
    }
};

function addExperienceFunction(UUID, data) {
    const sheet = SpreadsheetApp.openByUrl(SheetProfile).getSheetByName("ExperienceResponses");
    const jsonData = JSON.stringify(data);
    const id = generateUUID();

    const rowData = [id, UUID, jsonData, new Date()];
    sheet.appendRow(rowData);
    Activity.appendRow([UUID, new Date(), 'เพิ่มข้อมูลประสบการณ์การทำงาน']);

    return true;
};

function editExperienceFunction(id, data, UUID) {
    try {
        const sheet = SpreadsheetApp.openByUrl(SheetProfile).getSheetByName("ExperienceResponses");
        const values = sheet.getDataRange().getValues();
        const rowIndex = values.findIndex(row => row[0] === id);

        if (rowIndex === -1) {
            return false;
        }

        const jsonData = JSON.stringify(data);
        const timestamp = new Date();
        sheet.getRange(rowIndex + 1, 3, 1, 2).setValues([[jsonData, timestamp]]);

        Activity.appendRow([UUID, timestamp, 'แก้ไขข้อมูลประสบการณ์การทำงาน']);

        return true;
    } catch (error) {
        return false;
    }
};

function deleteExperienceFunction(key, UUID) {
    try {
        const sheet = SpreadsheetApp.openByUrl(SheetProfile).getSheetByName("ExperienceResponses");
        const values = sheet.getDataRange().getValues();
        const rowIndex = values.findIndex(row => row[0] === key);

        if (rowIndex === -1) {
            return false;
        }

        sheet.deleteRow(rowIndex + 1);
        const timestamp = new Date();

        Activity.appendRow([UUID, timestamp, 'ลบข้อมูลประสบการณ์การทำงาน']);

        return true;
    } catch (error) {
        return false;
    }
};

function addStudyFunction(UUID, data) {
    const sheet = SpreadsheetApp.openByUrl(SheetProfile).getSheetByName("StudyResponses");
    const jsonData = JSON.stringify(data);
    const id = generateUUID();

    const rowData = [id, UUID, jsonData, new Date()];
    sheet.appendRow(rowData);
    Activity.appendRow([UUID, new Date(), 'เพิ่มข้อมูลการศึกษา']);

    return true;
};

function editStudyFunction(id, data, UUID) {
    try {
        const sheet = SpreadsheetApp.openByUrl(SheetProfile).getSheetByName("StudyResponses");
        const values = sheet.getDataRange().getValues();
        const rowIndex = values.findIndex(row => row[0] === id);

        if (rowIndex === -1) {
            return false;
        }

        const jsonData = JSON.stringify(data);
        const timestamp = new Date();
        sheet.getRange(rowIndex + 1, 3, 1, 2).setValues([[jsonData, timestamp]]);

        Activity.appendRow([UUID, timestamp, 'แก้ไขข้อมูลการศึกษา']);

        return true;
    } catch (error) {
        return false;
    }
};

function deleteStudyFunction(key, UUID) {
    try {
        const sheet = SpreadsheetApp.openByUrl(SheetProfile).getSheetByName("StudyResponses");
        const values = sheet.getDataRange().getValues();
        const rowIndex = values.findIndex(row => row[0] === key);

        if (rowIndex === -1) {
            return false;
        }

        sheet.deleteRow(rowIndex + 1);
        const timestamp = new Date();

        Activity.appendRow([UUID, timestamp, 'ลบข้อมูลการศึกษา']);

        return true;
    } catch (error) {
        return false;
    }
};

function logCheckInOut(data) {
    const sheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName('Entering-Leaving');
    const { UUID, location, timestamp, isCheckIn, placeWork, noteWorking } = data;
    const today = new Date().toDateString(); 
    const rows = sheet.getDataRange().getValues();
    const key = generateUUID();

    let foundRow = null;

    for (let i = 1; i < rows.length; i++) {
        if (rows[i][1] === UUID) {
            const checkInDate = rows[i][3] ? new Date(rows[i][3]).toDateString() : null;

            if (checkInDate === today) {
                foundRow = i + 1;
                break;
            }
        }
    }

    if (isCheckIn) {
        if (foundRow) {
            return { status: 'error', message: 'คุณได้ Check-In แล้ววันนี้' };
        } else {
            sheet.appendRow([key, UUID, location, timestamp, '', placeWork, noteWorking]); 
            Activity.appendRow([UUID, new Date(), 'ลงเวลาเข้างาน/ออกงาน']);
        }
    } else {
        if (foundRow) {
            const checkOutValue = sheet.getRange(foundRow, 5).getValue();
            if (checkOutValue) {
                return { status: 'error', message: 'คุณได้ Check-Out แล้ววันนี้' };
            }
            sheet.getRange(foundRow, 5).setValue(timestamp); 
            Activity.appendRow([UUID, new Date(), 'ลงเวลาเข้างาน/ออกงาน']);
        } else {
            return { status: 'error', message: 'ไม่พบข้อมูล Check-In สำหรับ UUID นี้' };
        }
    }

    return { status: 'success', timestamp };
}

function getRealTimeData(UUID) {
    const sheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName('Entering-Leaving');
    const rows = sheet.getDataRange().getValues();

    let keyCheck = '';
    let checkIn = null;
    let checkOut = null;
    let placeWork = '';
    const today = new Date().toDateString(); 
    const allLogs = [];

    for (let i = 1; i < rows.length; i++) {
        if (rows[i][1] === UUID && rows[i][3]) {
            const ciObj = new Date(rows[i][3]);
            const checkInDate = !isNaN(ciObj.getTime()) ? ciObj.toDateString() : null;
            const checkInStr = rows[i][3] instanceof Date ? rows[i][3].toISOString() : String(rows[i][3]);
            const checkOutStr = rows[i][4] ? (rows[i][4] instanceof Date ? rows[i][4].toISOString() : String(rows[i][4])) : '';

            allLogs.push({
                key: String(rows[i][0] || ''),
                location: String(rows[i][2] || '-'),
                checkIn: checkInStr,
                checkOut: checkOutStr,
                placeWork: String(rows[i][5] || 'OFFICE'),
                note: String(rows[i][6] || '-')
            });

            if (checkInDate === today) {
                keyCheck = String(rows[i][0] || '');
                checkIn = checkInStr;
                checkOut = checkOutStr; 
                placeWork = String(rows[i][5] || 'OFFICE'); 
            }
        }
    }

    if (checkIn || checkOut) {
        return { status: 'success', keyCheck, checkIn, checkOut, placeWork, allLogs };
    } else {
        return { status: 'error', message: 'ไม่พบข้อมูลการเข้างานของวันนี้', allLogs };
    }
};

function requestChangeTimeCheck(data) {
    const sheet = SpreadsheetApp.openByUrl(SheetRequest).getSheetByName('Change-Time-Check-In/Out');
    const timeline = SpreadsheetApp.openByUrl(SheetRequest).getSheetByName('Timeline-ChangeTime');
    const today = new Date()
    const key = generateUUID();

    const rowData = [key, data.UUID, today, data.timeRequest, data.note, data.shift, data.oldtime, 'Pending', data.keyCheck]
    const timelineData = [key, data.UUID, today, data.note, 'Pending']
    sheet.appendRow(rowData);
    Activity.appendRow([data.UUID, today, 'ขอเปลี่ยนเวลา' + data.shift]);
    timeline.appendRow(timelineData);

    return { status: true }
};

function approveRequestCt(id, status, UUID) {
    try {
        const checkinout = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName('Entering-Leaving');
        const sheet = SpreadsheetApp.openByUrl(SheetRequest).getSheetByName('Change-Time-Check-In/Out');
        const timeline = SpreadsheetApp.openByUrl(SheetRequest).getSheetByName('Timeline-ChangeTime');
        const today = new Date();
        const values = sheet.getDataRange().getDisplayValues();
        const checkData = checkinout ? checkinout.getDataRange().getValues() : [];
        const rowIndex = values.findIndex(row => row[0] === id);

        const timelineData = [id, UUID, today, "-", status];

        if (rowIndex !== -1) {
            sheet.getRange(rowIndex + 1, 8).setValue(status);
            if (timeline) timeline.appendRow(timelineData);
            if (typeof Activity !== 'undefined' && Activity) {
                Activity.appendRow([UUID, today, (status === 'Success' ? 'อนุมัติ' : 'ปฏิเสธ') + 'การขอเปลี่ยนเวลา ที่ ' + id]);
            }

            const checkIndex = values[rowIndex] && values[rowIndex][8] ? checkData.findIndex(row => row[0] === values[rowIndex][8]) : -1;

            if (status === 'Success' && checkIndex !== -1 && checkinout) {
                const checkinDate = new Date(checkData[checkIndex][3]);
                const checkoutDate = new Date(checkData[checkIndex][4]);
                const checkStatus = values[rowIndex][5];
                const timeCheck = values[rowIndex][3];

                if (timeCheck && timeCheck.includes(':')) {
                    const [hours, minutes] = timeCheck.split(":").map(Number);

                    if (checkStatus === " เข้างาน :") {
                        checkinDate.setHours(hours, minutes, 0, 0); 
                        checkinout.getRange(checkIndex + 1, 4).setValue(checkinDate.toISOString());
                    } else {
                        checkoutDate.setHours(hours, minutes, 0, 0); 
                        checkinout.getRange(checkIndex + 1, 5).setValue(checkoutDate.toISOString());
                    }
                }
            }

            // Notify requester
            try {
                const requesterUUID = values[rowIndex][1];
                if (requesterUUID && typeof createNotification === 'function') {
                    const isApproved = status === 'Approved' || status === 'Success' || status === 'อนุมัติ';
                    createNotification({
                        targetUUID: requesterUUID,
                        senderUUID: UUID,
                        title: `คำขอเปลี่ยนเวลา (${id}) ${isApproved ? 'ได้รับการอนุมัติแล้ว' : 'ไม่ได้รับการอนุมัติ'}`,
                        message: `คำขอเปลี่ยนเวลาทำงาน (${id}) ของคุณได้รับการ${isApproved ? 'อนุมัติแล้ว' : 'ปฏิเสธ'}`,
                        type: isApproved ? 'APPROVE' : 'REJECT',
                        refId: id,
                        linkPage: 4
                    });
                }
            } catch (errNoti) {
                Logger.log('Notification error in approveRequestCt: ' + errNoti.message);
            }

            return { status: true, msg: 'ดำเนินการสำเร็จ' };
        }
        return { status: false, msg: 'ไม่พบเอกสาร ' + id };
    } catch (e) {
        Logger.log('Error in approveRequestCt: ' + e.message);
        return { status: false, msg: e.message };
    }
};

/**
 * Add New User by Admin
 * Handles complete creation of new employee across ID-Users and SheetProfile responses
 */
function addNewUserByAdmin(payload) {
    try {
        if (!payload || !payload.general) {
            return { status: false, msg: 'ข้อมูลไม่ครบถ้วน กรุณาระบุข้อมูลทั่วไป' };
        }

        const gen = payload.general;
        const prefix = (gen.prefix || 'นาย').trim();
        const firstName = (gen.firstName || '').trim();
        const lastName = (gen.lastName || '').trim();
        if (!firstName || !lastName) {
            return { status: false, msg: 'กรุณาระบุชื่อและนามสกุลให้ครบถ้วน' };
        }

        const org = payload.organization || {};
        const contact = payload.contactAddress || {};
        const salary = payload.salary || {};

        const sheetUser = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
        if (!sheetUser) {
            return { status: false, msg: 'ไม่พบชีต ID-Users' };
        }

        const existingValues = sheetUser.getDataRange().getValues();
        let maxEmpNum = 0;
        existingValues.slice(1).forEach(r => {
            const code = String(r[1] || '').trim();
            const match = code.match(/EMP-(\d+)/i);
            if (match) {
                const num = parseInt(match[1], 10);
                if (num > maxEmpNum) maxEmpNum = num;
            }
        });

        // Determine employee ID (code)
        let empCode = (org.empId || '').trim();
        if (!empCode) {
            empCode = 'EMP-' + String(maxEmpNum + 1).padStart(3, '0');
        }

        // Generate UUID
        const UUID = 'USR-' + Utilities.getUuid();
        const defaultPassword = org.password || '123456';

        // Profile Photo
        let profileUrl = gen.profileUrl || '';
        if (gen.profileBase64 && typeof FolderUsers !== 'undefined' && FolderUsers) {
            try {
                const folder = DriveApp.getFolderById(FolderUsers);
                const rawBase64 = gen.profileBase64.replace(/^data:image\/\w+;base64,/, '');
                const blob = Utilities.newBlob(
                    Utilities.base64Decode(rawBase64),
                    gen.profileMime || 'image/jpeg',
                    `profile_${Date.now()}_${empCode}.jpg`
                );
                const file = folder.createFile(blob);
                file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
                profileUrl = "https://lh3.googleusercontent.com/d/" + file.getId();
            } catch (errDrive) {
                Logger.log('Drive profile upload error: ' + errDrive.message);
            }
        }
        if (!profileUrl) {
            profileUrl = 'https://raw.githubusercontent.com/JacketJK/image/main/uploads/nonuser.png';
        }

        const email = (contact.email || '').trim() || `${empCode.toLowerCase()}@esmartoffice.local`;
        const phone = (contact.phone || '').trim() || '-';
        const bureau = (org.department || 'สำนักบริหารกลาง').trim();
        const workGroup = (org.department || 'กลุ่มงานทั่วไป').trim();
        const position = (org.position || 'เจ้าหน้าที่ธุรการ').trim();
        const usageRights = (org.usageRights || '5').trim();

        // Row in ID-Users:
        // [0:UUID, 1:Username, 2:Password, 3:Prefix, 4:FirstName, 5:Surname, 6:Unique/CitizenID, 7:Bureau, 8:WorkGroup, 9:JobPosition, 10:TelephoneNumber, 11:EMail, 12:Profile, 13:UsageRights, 14:LineToken, 15:Status, 16:isActive, 17:Nickname]
        const rowData = [
            UUID,
            empCode,
            "'" + defaultPassword,
            prefix,
            firstName,
            lastName,
            gen.idCard || gen.passportNo || '',
            bureau,
            workGroup,
            position,
            "'" + phone,
            email,
            profileUrl,
            usageRights,
            contact.lineId || '',
            org.employmentStatus || 'พนักงานประจำ',
            true,
            gen.nickname || ''
        ];

        sheetUser.appendRow(rowData);
        ensureProfileSecurityRows_(UUID);

        // Save detailed profile sub-sheets
        // 1. FormResponses (General & Profile)
        const formDataPayload = {
            general: {
                prefix: prefix,
                firstName: firstName,
                lastName: lastName,
                firstNameEn: gen.firstNameEn || '',
                lastNameEn: gen.lastNameEn || '',
                nickname: gen.nickname || '',
                nicknameEn: gen.nicknameEn || '',
                birthdate: gen.birthdate || '',
                nationalityType: gen.nationType || 'TH',
                gender: gen.gender || 'M',
                citizenID: gen.idCard || '',
                taxID: gen.taxId || '',
                passportNumber: gen.passportNo || '',
                workPermitNumber: gen.workPermitNo || '',
                workPermitExpiry: gen.workPermitExpire || '',
                issueDate: gen.workPermitIssue || ''
            },
            profile: {
                bloodGroup: gen.bloodGroup || 'O',
                religion: gen.religion || 'พุทธ',
                weight: gen.weight || '',
                height: gen.height || '',
                notes: gen.notes || ''
            }
        };
        try { saveFormDataToSheet(UUID, formDataPayload); } catch (e1) { Logger.log('saveFormData error: ' + e1.message); }

        // 2. InformationResponses (Employment & Org)
        const infoPayload = {
            information: {
                employeeId: empCode,
                department: bureau,
                position: position,
                manager: org.manager || ''
            },
            employment: {
                workShift: org.shift || 'กะปกติ (08:30 - 17:30)',
                holidayCalendar: org.holidayCalendar || 'วันหยุดราชการประจำปี',
                employmentStatus: org.employmentStatus || 'พนักงานประจำ',
                employmentType: org.employmentType || 'รายเดือน'
            },
            dates: {
                startDate: org.startDate || '',
                systemStartDate: org.systemStartDate || '',
                confirmationDate: org.officialDate || ''
            },
            workplace: {
                location: org.workplace || 'สำนักงานใหญ่',
                recordAttendance: org.recordWorktime !== '0'
            }
        };
        try { saveFormInformationToSheet(UUID, infoPayload); } catch (e2) { Logger.log('saveFormInfo error: ' + e2.message); }

        // 3. AddressResponses (Contact & Address)
        const addrPayload = {
            contact: {
                email: email,
                phone: phone,
                lineId: contact.lineId || '',
                telegramId: contact.telegramId || ''
            },
            registeredAddress: contact.idCardAddress || {},
            currentAddress: contact.currentAddress || {},
            emergency: contact.emergencyContact || {}
        };
        try { saveFormAddressToSheet(UUID, addrPayload); } catch (e3) { Logger.log('saveFormAddress error: ' + e3.message); }

        // 4. SalaryResponses (Salary & Payment)
        const salPayload = {
            salary: {
                paymentMethod: salary.payMethod || 'BK',
                bank: salary.bank || '',
                accountNumber: salary.accountNumber || '',
                paymentType: salary.paymentType || 'โอนเงินผ่านธนาคาร',
                amount: salary.salaryAmount || '0'
            }
        };
        try { saveFormSalaryToSheet(UUID, salPayload); } catch (e4) { Logger.log('saveFormSalary error: ' + e4.message); }

        // Activity Log
        try {
            if (typeof Activity !== 'undefined' && Activity) {
                Activity.appendRow([payload.adminUUID || UUID, new Date(), `เพิ่มผู้ใช้งานใหม่: ${prefix}${firstName} ${lastName} (${empCode})`]);
            }
        } catch (eLog) {}

        return {
            status: true,
            success: true,
            UUID: UUID,
            empId: empCode,
            fullName: `${prefix}${firstName} ${lastName}`,
            profile: profileUrl,
            msg: `เพิ่มผู้ใช้งาน ${prefix}${firstName} ${lastName} (${empCode}) เข้าสู่ระบบสำเร็จ!`
        };
    } catch (e) {
        Logger.log('addNewUserByAdmin error: ' + e.message);
        return { status: false, success: false, msg: 'เกิดข้อผิดพลาดในการบันทึก: ' + e.message };
    }
};

// ==============================================================
// PROFILE DOCUMENT STORAGE & VIEWER SYSTEM (DocumentResponses)
// ==============================================================

function getProfileDocumentDriveFolder() {
    const candidates = [
        typeof FolderProfiles !== 'undefined' ? FolderProfiles : '',
        typeof FolderUsers !== 'undefined' ? FolderUsers : '',
        typeof FolderForm !== 'undefined' ? FolderForm : ''
    ];
    for (let i = 0; i < candidates.length; i++) {
        const fid = String(candidates[i] || '').trim();
        if (fid) {
            try {
                return DriveApp.getFolderById(fid);
            } catch (e) { }
        }
    }
    return DriveApp.getRootFolder();
}

function getProfileDocuments(UUID) {
    try {
        const cleanUUID = String(UUID || '').replace(/^'/, '').trim();
        const emptyDocs = { cat1: [], cat2: [], cat3: [], cat4: [] };
        if (!cleanUUID) return { status: true, documents: emptyDocs };

        const sheet = getProfileSheet("DocumentResponses", ["UUID", "UpdatedAt", "Data"]);
        if (!sheet) return { status: true, documents: emptyDocs };

        const values = sheet.getDataRange().getValues();
        for (let i = 1; i < values.length; i++) {
            const rowUid = String(values[i][0] || '').replace(/^'/, '').trim();
            if (rowUid === cleanUUID && values[i][2]) {
                try {
                    const parsed = typeof values[i][2] === 'string' ? JSON.parse(values[i][2]) : values[i][2];
                    return {
                        status: true,
                        documents: {
                            cat1: Array.isArray(parsed.cat1) ? parsed.cat1 : [],
                            cat2: Array.isArray(parsed.cat2) ? parsed.cat2 : [],
                            cat3: Array.isArray(parsed.cat3) ? parsed.cat3 : [],
                            cat4: Array.isArray(parsed.cat4) ? parsed.cat4 : []
                        }
                    };
                } catch (pe) { }
            }
        }
        return { status: true, documents: emptyDocs };
    } catch (e) {
        Logger.log('getProfileDocuments error: ' + e.message);
        return { status: false, msg: e.message, documents: { cat1: [], cat2: [], cat3: [], cat4: [] } };
    }
}

function saveProfileDocumentsBatch(UUID, categoryIndex, filesArray, operatorUUID) {
    try {
        const cleanUUID = String(UUID || '').replace(/^'/, '').trim();
        if (!cleanUUID) return { status: false, msg: 'ไม่พบรหัสผู้ใช้งาน (UUID)' };
        if (!Array.isArray(filesArray) || filesArray.length === 0) {
            return { status: false, msg: 'ไม่มีไฟล์ที่ต้องการบันทึก' };
        }

        const catKey = 'cat' + (Number(categoryIndex) || 1);
        const catNames = {
            1: 'สำเนาวุฒิการศึกษา (ทรานสคริป)',
            2: 'เอกสารอบรม (แฟ้มสะสมผลงาน)',
            3: 'สำเนาบัตรประชาชน (หนังสือเดินทาง)',
            4: 'สำเนาทะเบียนบ้าน'
        };
        const catTitle = catNames[Number(categoryIndex) || 1] || ('หมวดเอกสารที่ ' + categoryIndex);

        const sheet = getProfileSheet("DocumentResponses", ["UUID", "UpdatedAt", "Data"]);
        if (!sheet) return { status: false, msg: 'ไม่สามารถเปิดชีต DocumentResponses ได้' };

        const values = sheet.getDataRange().getValues();
        let targetRowIndex = -1;
        let currentDocs = { cat1: [], cat2: [], cat3: [], cat4: [] };

        for (let i = 1; i < values.length; i++) {
            const rowUid = String(values[i][0] || '').replace(/^'/, '').trim();
            if (rowUid === cleanUUID) {
                targetRowIndex = i + 1;
                if (values[i][2]) {
                    try {
                        const parsed = typeof values[i][2] === 'string' ? JSON.parse(values[i][2]) : values[i][2];
                        currentDocs = {
                            cat1: Array.isArray(parsed.cat1) ? parsed.cat1 : [],
                            cat2: Array.isArray(parsed.cat2) ? parsed.cat2 : [],
                            cat3: Array.isArray(parsed.cat3) ? parsed.cat3 : [],
                            cat4: Array.isArray(parsed.cat4) ? parsed.cat4 : []
                        };
                    } catch (pe) { }
                }
                break;
            }
        }

        const folder = getProfileDocumentDriveFolder();
        const proto = 'https:/' + '/';
        const uploadedNames = [];

        filesArray.forEach((f) => {
            if (!f || !f.base64) return;
            const rawB64 = String(f.base64).replace(/^data:[^;]+;base64,/, '');
            const mime = f.mimeType || 'application/pdf';
            const fName = f.name || ('document_' + Date.now() + '.pdf');
            const blob = Utilities.newBlob(Utilities.base64Decode(rawB64), mime, `${cleanUUID}_cat${categoryIndex}_${fName}`);
            const driveFile = folder.createFile(blob);
            try {
                driveFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
            } catch (se) { }

            const fileId = driveFile.getId();
            const docItem = {
                id: 'DOC-' + Utilities.getUuid().slice(0, 8).toUpperCase(),
                fileId: fileId,
                name: fName,
                mimeType: mime,
                size: f.size || 0,
                categoryIndex: Number(categoryIndex) || 1,
                viewUrl: proto + 'drive.google.com/file/d/' + fileId + '/view',
                previewUrl: proto + 'drive.google.com/file/d/' + fileId + '/preview',
                downloadUrl: proto + 'drive.google.com/uc?export=download&id=' + fileId,
                thumbUrl: proto + 'lh3.googleusercontent.com/d/' + fileId,
                uploadedAt: formatThaiDateTimeStr(new Date())
            };
            currentDocs[catKey].push(docItem);
            uploadedNames.push(fName);
        });

        const jsonStr = JSON.stringify(currentDocs);
        if (targetRowIndex !== -1) {
            sheet.getRange(targetRowIndex, 2, 1, 2).setValues([[new Date(), jsonStr]]);
        } else {
            sheet.appendRow([cleanUUID, new Date(), jsonStr]);
        }

        if (typeof Activity !== 'undefined' && Activity && uploadedNames.length > 0) {
            Activity.appendRow([operatorUUID || cleanUUID, new Date(), `บันทึกเอกสาร ${catTitle}: ${uploadedNames.join(', ')}`]);
        }

        return {
            status: true,
            msg: `บันทึกเอกสาร ${uploadedNames.length} ไฟล์ เรียบร้อยแล้ว`,
            documents: currentDocs
        };
    } catch (e) {
        Logger.log('saveProfileDocumentsBatch error: ' + e.message);
        return { status: false, msg: 'เกิดข้อผิดพลาดในการบันทึกเอกสาร: ' + e.message };
    }
}

function deleteProfileDocument(UUID, categoryIndex, docId, operatorUUID) {
    try {
        const cleanUUID = String(UUID || '').replace(/^'/, '').trim();
        if (!cleanUUID || !docId) return { status: false, msg: 'ข้อมูลไม่ครบถ้วน' };

        const catKey = 'cat' + (Number(categoryIndex) || 1);
        const catNames = {
            1: 'สำเนาวุฒิการศึกษา (ทรานสคริป)',
            2: 'เอกสารอบรม (แฟ้มสะสมผลงาน)',
            3: 'สำเนาบัตรประชาชน (หนังสือเดินทาง)',
            4: 'สำเนาทะเบียนบ้าน'
        };
        const catTitle = catNames[Number(categoryIndex) || 1] || ('หมวดเอกสารที่ ' + categoryIndex);

        const sheet = getProfileSheet("DocumentResponses", ["UUID", "UpdatedAt", "Data"]);
        if (!sheet) return { status: false, msg: 'ไม่พบชีต DocumentResponses' };

        const values = sheet.getDataRange().getValues();
        for (let i = 1; i < values.length; i++) {
            const rowUid = String(values[i][0] || '').replace(/^'/, '').trim();
            if (rowUid === cleanUUID && values[i][2]) {
                let parsed = {};
                try {
                    parsed = typeof values[i][2] === 'string' ? JSON.parse(values[i][2]) : values[i][2];
                } catch (pe) { }
                const currentDocs = {
                    cat1: Array.isArray(parsed.cat1) ? parsed.cat1 : [],
                    cat2: Array.isArray(parsed.cat2) ? parsed.cat2 : [],
                    cat3: Array.isArray(parsed.cat3) ? parsed.cat3 : [],
                    cat4: Array.isArray(parsed.cat4) ? parsed.cat4 : []
                };

                const list = currentDocs[catKey] || [];
                let removedItem = null;
                currentDocs[catKey] = list.filter(item => {
                    if (item.id === docId || item.fileId === docId) {
                        removedItem = item;
                        return false;
                    }
                    return true;
                });

                if (removedItem && removedItem.fileId) {
                    try {
                        DriveApp.getFileById(removedItem.fileId).setTrashed(true);
                    } catch (de) { }
                }

                sheet.getRange(i + 1, 2, 1, 2).setValues([[new Date(), JSON.stringify(currentDocs)]]);

                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([operatorUUID || cleanUUID, new Date(), `ลบเอกสาร ${catTitle}: ${removedItem ? removedItem.name : docId}`]);
                }

                return {
                    status: true,
                    msg: 'ลบเอกสารเรียบร้อยแล้ว',
                    documents: currentDocs
                };
            }
        }
        return { status: false, msg: 'ไม่พบรายการเอกสารที่ต้องการลบ' };
    } catch (e) {
        Logger.log('deleteProfileDocument error: ' + e.message);
        return { status: false, msg: e.message };
    }
}

function getProfileDocumentContent(fileId) {
    try {
        const cleanId = String(fileId || '').trim();
        if (!cleanId) return { status: false, msg: 'ไม่พบรหัสไฟล์' };
        const file = DriveApp.getFileById(cleanId);
        const blob = file.getBlob();
        const b64 = Utilities.base64Encode(blob.getBytes());
        return {
            status: true,
            fileId: cleanId,
            name: file.getName(),
            mimeType: blob.getContentType() || 'application/pdf',
            base64: b64
        };
    } catch (e) {
        Logger.log('getProfileDocumentContent error: ' + e.message);
        return { status: false, msg: 'ไม่สามารถดึงเนื้อหาไฟล์ได้: ' + e.message };
    }
}
