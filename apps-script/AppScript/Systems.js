function saveAddDocumentData(data) {
    if (!data) {
        Logger.log('saveAddDocumentData called without data');
        return { status: false, msg: 'ไม่พบข้อมูลที่ส่งมา' };
    }
    const sheet = SpreadsheetApp.openByUrl(SheetForm).getSheetByName("FormDownload");
    const folder = DriveApp.getFolderById(FolderForm);
    const newID = generateUUID();
    const timestamp = new Date();

    const rowData = [
        newID,
        data.addDocumentForm1 || '',
        data.addDocumentForm2 || '',
        "",
        "'" + timestamp,
        true,
        data.creater || '',
        "0",
    ];
    sheet.appendRow(rowData);
    Activity.appendRow([data.creater || '', timestamp, 'เพิ่มแบบฟอร์มเอกสารประเภท' + (data.addDocumentForm1 || '')]);

    const uploadedFiles = data.files || [];
    const fileUrls = [];

    for (let file of uploadedFiles) {
        if (!file || !file.bytes) continue;
        const decodedBytes = Utilities.base64Decode(file.bytes); 
        const blob = Utilities.newBlob(decodedBytes, file.mimeType, file.fileName); 
        const driveFile = folder.createFile(blob); 
        driveFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); 
        fileUrls.push(driveFile.getUrl());
    }

    if (fileUrls.length > 0) {
        sheet.getRange(sheet.getLastRow(), 4).setValue(fileUrls.join(", "));
    }

    return {
        status: true,
        msg: 'บันทึกข้อมูลสำเร็จ'
    };
};

function getDataFormDownload() {
    const sheet = SpreadsheetApp.openByUrl(SheetForm).getSheetByName("FormDownload");
    const sheetUser = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
    const data = sheet.getDataRange().getValues().slice(1);
    const dataUser = sheetUser.getDataRange().getValues().slice(1);

    const userMap = new Map(dataUser.map(row => [row[0], row])); 
  
    const result = data.map(row => {
        const key = row[6]; 
        const userRow = userMap.get(key); 
        if (!userRow) {
            return [...row, 'ไม่พบข้อมูล', 'https://cdn.jsdelivr.net/gh/JacketJK/image/nonuser.png', '-'];
        }

        const fullName = userRow[3] + userRow[4] + " " + userRow[5];
        const imageProfile = userRow[12];
        const position = userRow[8];
                
        return [...row, fullName, imageProfile, position]; 
    });

    return result; 
};

function swiftStatusFormDownload(data) {
    const sheet = SpreadsheetApp.openByUrl(SheetForm).getSheetByName("FormDownload");
    const checkID = sheet.getRange('A2:A' + sheet.getLastRow()).getValues().flat();
    
    const rowIndex = checkID.findIndex(id => id === data.key);

    if (rowIndex !== -1) {
        const targetRow = rowIndex + 2; 
        sheet.getRange(targetRow, 6).setValue(data.status ? 'TRUE' : 'FALSE');
        Activity.appendRow([data.UUID, new Date(), data.status ? 'เปิดการใช้งานแบบฟอร์มเอกสาร' + data.key : 'ปิดการใช้งานแบบฟอร์มเอกสาร' + data.key])
        return 'Success';
    } else {
        return 'False'; 
    }
};

function countFormDownload(rowID, UUID) {
    try {
        const sheet = SpreadsheetApp.openByUrl(SheetForm).getSheetByName("FormDownload");
        const checkID = sheet.getRange('A2:A' + sheet.getLastRow()).getValues().flat(); 
        const timestamp = new Date();
        const rowIndex = checkID.findIndex(id => id === rowID); 

        if (rowIndex !== -1) {
            const targetRow = rowIndex + 2; 
            const countCell = sheet.getRange(targetRow, 8); 
            const currentCount = parseInt(countCell.getValue(), 10) || 0; 
            countCell.setValue(currentCount + 1);
            Activity.appendRow([UUID, timestamp, 'ดาวน์โหลดแบบฟอร์มเอกสาร' + rowID]);

            return 'Success';
        } else {
            return 'False';
        }
    } catch (error) {
        Logger.log(`Error in countFormDownload: ${error.message}`);
        return 'Error';
    }
};

// User Systems
function checkedStatusUser(obj, UUID) {
    const sheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
    const uuidColumn = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues();
    const timestamp = new Date();

    const rowIndex = uuidColumn.findIndex(row => row[0] === obj.UUID);

    if (rowIndex !== -1) {
        const targetRow = rowIndex + 1;
        sheet.getRange(targetRow, 17, 1, 1).setValue(obj.status);
        Activity.appendRow([UUID, timestamp, 'เปลี่ยนสถานะผู้ใช้งาน ' + obj.UUID]);
    };
};

/**
 * ลบแถวข้อมูลที่ตรงกับ UID ที่ระบุในชีท โดยวนลูปย้อนหลังจากล่างขึ้นบน
 */
function deleteRowsMatchingUID(sheet, targetUID, maxColsToCheck) {
    if (!sheet) return 0;
    try {
        const lastRow = sheet.getLastRow();
        if (lastRow <= 1) return 0;

        const maxCols = maxColsToCheck || 4;
        const rows = sheet.getDataRange().getValues();
        const cleanTarget = String(targetUID || '').replace(/^'/, '').trim();
        if (!cleanTarget) return 0;

        let deletedCount = 0;
        // วนลูปย้อนหลังจากล่างขึ้นบน เพื่อไม่ให้ index ของแถวด้านบนเลื่อน
        for (let r = rows.length - 1; r >= 1; r--) {
            const row = rows[r];
            const checkLimit = Math.min(row.length, maxCols);
            let isMatch = false;
            for (let c = 0; c < checkLimit; c++) {
                const cellVal = String(row[c] || '').replace(/^'/, '').trim();
                if (cellVal === cleanTarget) {
                    isMatch = true;
                    break;
                }
            }

            if (isMatch) {
                sheet.deleteRow(r + 1);
                deletedCount++;
            }
        }
        return deletedCount;
    } catch (e) {
        Logger.log('Error deleting rows in sheet ' + (sheet ? sheet.getName() : '') + ': ' + e.message);
        return 0;
    }
};

/**
 * ลบข้อมูล UID ที่ตรงกันในทุกแท็บชีทของ Spreadsheet ตาม URL ที่ระบุ
 */
function deleteUIDFromSpreadsheetUrl(spreadsheetUrl, targetUID, maxColsToCheck) {
    if (!spreadsheetUrl || spreadsheetUrl.toString().trim() === '') return 0;
    try {
        const ss = SpreadsheetApp.openByUrl(spreadsheetUrl);
        if (!ss) return 0;
        const sheets = ss.getSheets();
        let total = 0;
        for (let i = 0; i < sheets.length; i++) {
            total += deleteRowsMatchingUID(sheets[i], targetUID, maxColsToCheck);
        }
        return total;
    } catch (e) {
        Logger.log('Could not open spreadsheet by URL ' + spreadsheetUrl + ': ' + e.message);
        return 0;
    }
};

/**
 * ลบข้อมูลผู้ใช้งานและลบข้อมูลของ UID นั้นในชีทอื่นๆ ทั้งหมดในระบบ (Cascade Delete)
 */
function deleteUserByAdmin(UUID, UserID) {
    try {
        const cleanTargetUID = String(UserID || '').replace(/^'/, '').trim();
        if (!cleanTargetUID) {
            return { status: false, msg: 'ไม่พบรหัสผู้ใช้งานที่ต้องการลบ' };
        }

        let totalDeletedRecords = 0;
        const timestamp = new Date();

        // 1. ลบจาก SheetUsers (ID-Users, Entering-Leaving, Log, Notifications)
        if (typeof SheetUsers !== 'undefined' && SheetUsers) {
            totalDeletedRecords += deleteUIDFromSpreadsheetUrl(SheetUsers, cleanTargetUID, 4);
        }

        // 2. ลบจาก SheetProfile ทุกแท็บ (FormResponses, InformationResponses, SalaryResponses, Address, Family, Study, Experience)
        if (typeof SheetProfile !== 'undefined' && SheetProfile) {
            totalDeletedRecords += deleteUIDFromSpreadsheetUrl(SheetProfile, cleanTargetUID, 4);
        }

        // 3. ลบจาก SheetRequest ทุกแท็บ (Leave-Requests, OT-Requests, Change-Time, Warning-Letters, Welfare-Claims)
        if (typeof SheetRequest !== 'undefined' && SheetRequest) {
            totalDeletedRecords += deleteUIDFromSpreadsheetUrl(SheetRequest, cleanTargetUID, 4);
        }

        // 4. ลบจาก SheetForm ทุกแท็บ (Contracts, LetterCertificates, Workloads)
        if (typeof SheetForm !== 'undefined' && SheetForm) {
            totalDeletedRecords += deleteUIDFromSpreadsheetUrl(SheetForm, cleanTargetUID, 4);
        }

        // 5. ลบจาก SheetEvaluate ทุกแท็บ (ProbationStaff, EvaluateAssignments, Evaluations)
        if (typeof SheetEvaluate !== 'undefined' && SheetEvaluate) {
            totalDeletedRecords += deleteUIDFromSpreadsheetUrl(SheetEvaluate, cleanTargetUID, 4);
        }

        // 6. ลบจาก SheetRoom (RoomBookings) และ SheetCar (CarBookings)
        if (typeof SheetRoom !== 'undefined' && SheetRoom) {
            totalDeletedRecords += deleteUIDFromSpreadsheetUrl(SheetRoom, cleanTargetUID, 4);
        }
        if (typeof SheetCar !== 'undefined' && SheetCar) {
            totalDeletedRecords += deleteUIDFromSpreadsheetUrl(SheetCar, cleanTargetUID, 4);
        }

        // 7. บันทึกประวัติในชีท Activity
        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, timestamp, 'ลบผู้ใช้งาน ' + cleanTargetUID + ' และข้อมูลที่เกี่ยวข้องทั้งหมด (' + totalDeletedRecords + ' รายการ)']);
        }

        return {
            status: true,
            msg: 'ลบข้อมูลผู้ใช้งานและข้อมูลที่เกี่ยวข้องทั้งหมดสำเร็จ (' + totalDeletedRecords + ' รายการ)',
            deletedCount: totalDeletedRecords
        };
    } catch (err) {
        Logger.log('Error in deleteUserByAdmin: ' + err.message);
        return { status: false, msg: 'เกิดข้อผิดพลาดในการลบข้อมูล: ' + err.message };
    }
};

function getMeetingRoom() {
    const sheet = SpreadsheetApp.openByUrl(SheetRoom)
    const values = sheet.getSheetByName("MeetingRoom");
    var data = values.getDataRange().getValues().slice(1);

    data = data.filter(function(row) {
        return row[5] == true;
    });

    return data;
}

function getDataForCar() {
    const sheet = SpreadsheetApp.openByUrl(SheetCar)
    const values = sheet.getSheetByName("Car");
    var data = values.getDataRange().getValues().slice(1);

    data = data.filter(function(row) {
        return row[11] == true;
    });
    
    return data; 
}