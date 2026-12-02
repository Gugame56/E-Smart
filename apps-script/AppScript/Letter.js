/**
 * Letter & Certificate Issuing System - Backend Service
 * Google Apps Script backend for requesting and issuing employment / salary certificates
 */

function getLetterSpreadsheet() {
    try {
        if (typeof SheetForm !== 'undefined' && SheetForm && SheetForm.toString().trim() !== '') {
            return SpreadsheetApp.openByUrl(SheetForm);
        }
    } catch (e) {
        Logger.log('Could not open SheetForm by URL: ' + e.message);
    }
    return typeof getMainSpreadsheet === 'function' ? getMainSpreadsheet() : SpreadsheetApp.getActiveSpreadsheet();
};

function getLetterSheet() {
    const ss = getLetterSpreadsheet();
    const sheetName = 'LetterCertificates';
    let sheet = ss.getSheetByName(sheetName);
    const headers = [
        'RequestID', 'DocNo', 'UUID', 'RequesterName', 'Department', 
        'Position', 'Salary', 'LetterType', 'Language', 'Purpose', 
        'Destination', 'NeededDate', 'ReceiveType', 'Status', 
        'ApprovedBy', 'ApprovedAt', 'Remark', 'CreatedAt'
    ];

    if (!sheet) {
        sheet = ss.insertSheet(sheetName);
        sheet.appendRow(headers);
        sheet.setFrozenRows(1);
    }
    return sheet;
};

// -------------------------------------------------------------
// 1. SAVE LETTER REQUEST (ยื่นคำขอออกหนังสือรับรอง)
// -------------------------------------------------------------

function saveLetterRequest(data, UUID) {
    try {
        const sheet = getLetterSheet();
        const requestId = generateUUID();
        const now = new Date();
        const yearTh = now.getFullYear() + 543;
        
        // Count existing rows for running number
        const lastRow = sheet.getLastRow();
        const docRunningNo = String(Math.max(1, lastRow)).padStart(4, '0');
        const docNo = `ศธ ๐๒๑๐/${docRunningNo}`;

        const row = [
            requestId,
            docNo,
            UUID || '',
            data.requesterName || '',
            data.department || '',
            data.position || '',
            data.salary || '0',
            data.letterType || 'หนังสือรับรองการทำงาน',
            data.language || 'ไทย',
            data.purpose || '',
            data.destination || 'ผู้ที่เกี่ยวข้อง',
            data.neededDate || '',
            data.receiveType || 'ไฟล์ดิจิทัล (PDF)',
            'รอดำเนินการ',
            '',
            '',
            data.remark || '',
            now
        ];

        sheet.appendRow(row);

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, now, 'ยื่นคำขอออก' + data.letterType + ' (เลขที่ ' + docNo + ')']);
        }

        return {
            status: true,
            msg: 'ยื่นคำขอออกหนังสือรับรองสำเร็จ',
            requestId: requestId,
            docNo: docNo
        };
    } catch (error) {
        Logger.log('Error in saveLetterRequest: ' + error.message);
        return {
            status: false,
            msg: 'เกิดข้อผิดพลาด: ' + error.message
        };
    }
};

// -------------------------------------------------------------
// 2. GET LETTER REQUESTS (ดึงรายการคำขอ)
// -------------------------------------------------------------

function getLetterRequests(userUUID) {
    try {
        const sheet = getLetterSheet();
        const data = sheet.getDataRange().getValues();

        if (data.length <= 1) return { myRequests: [], allRequests: [] };

        const myRequests = [];
        const allRequests = [];

        for (let i = 1; i < data.length; i++) {
            const row = data[i];
            const item = {
                requestId: row[0],
                docNo: row[1],
                uuid: row[2],
                requesterName: row[3],
                department: row[4],
                position: row[5],
                salary: row[6],
                letterType: row[7],
                language: row[8],
                purpose: row[9],
                destination: row[10],
                neededDate: row[11],
                receiveType: row[12],
                status: row[13] || 'รอดำเนินการ',
                approvedBy: row[14],
                approvedAt: row[15] instanceof Date ? formatToDateThai(row[15]) : String(row[15] || ''),
                remark: row[16],
                createdAt: row[17] instanceof Date ? formatToDateThai(row[17]) : String(row[17] || '')
            };

            if (row[2] === userUUID) {
                myRequests.push(item);
            }
            allRequests.push(item);
        }

        return {
            myRequests: myRequests,
            allRequests: allRequests
        };
    } catch (error) {
        Logger.log('Error in getLetterRequests: ' + error.message);
        return { myRequests: [], allRequests: [] };
    }
};

// -------------------------------------------------------------
// 3. GET LETTER DETAIL FOR PRINTING (ดึงรายละเอียดสำหรับพิมพ์)
// -------------------------------------------------------------

function getLetterDetail(requestId) {
    try {
        const sheet = getLetterSheet();
        const data = sheet.getDataRange().getValues();

        for (let i = 1; i < data.length; i++) {
            const row = data[i];
            if (row[0] === requestId) {
                const now = new Date();
                const thaiMonths = [
                    'มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน',
                    'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'
                ];
                const engMonths = [
                    'January', 'February', 'March', 'April', 'May', 'June',
                    'July', 'August', 'September', 'October', 'November', 'December'
                ];

                const issueDateThai = `${now.getDate()} ${thaiMonths[now.getMonth()]} พ.ศ. ${now.getFullYear() + 543}`;
                const issueDateEng = `${now.getDate()} ${engMonths[now.getMonth()]} ${now.getFullYear()}`;

                return {
                    status: true,
                    data: {
                        requestId: row[0],
                        docNo: row[1],
                        uuid: row[2],
                        requesterName: row[3],
                        department: row[4],
                        position: row[5],
                        salary: row[6],
                        letterType: row[7],
                        language: row[8],
                        purpose: row[9],
                        destination: row[10],
                        neededDate: row[11],
                        receiveType: row[12],
                        status: row[13],
                        approvedBy: row[14],
                        approvedAt: row[15] instanceof Date ? formatToDateThai(row[15]) : String(row[15] || ''),
                        remark: row[16],
                        createdAt: row[17] instanceof Date ? formatToDateThai(row[17]) : String(row[17] || ''),
                        issueDateThai: issueDateThai,
                        issueDateEng: issueDateEng,
                        agencyName: typeof AgencyName !== 'undefined' ? AgencyName : 'E-Smart Office Agency',
                        title: typeof Title !== 'undefined' ? Title : 'สำนักงานอิเล็กทรอนิกส์',
                        logoUrl: typeof LogoSystem !== 'undefined' ? LogoSystem : ''
                    }
                };
            }
        }
        return { status: false, msg: 'ไม่พบรายการคำขอที่ระบุ' };
    } catch (error) {
        Logger.log('Error in getLetterDetail: ' + error.message);
        return { status: false, msg: error.message };
    }
};

// -------------------------------------------------------------
// 4. UPDATE LETTER STATUS (อนุมัติ / ปฏิเสธ / ออกเอกสาร)
// -------------------------------------------------------------

function updateLetterStatus(requestId, status, remark, UUID, approverName) {
    try {
        const sheet = getLetterSheet();
        const data = sheet.getDataRange().getValues();
        const timestamp = new Date();

        for (let i = 1; i < data.length; i++) {
            if (data[i][0] === requestId) {
                const targetRow = i + 1;
                sheet.getRange(targetRow, 14).setValue(status);              // Status
                sheet.getRange(targetRow, 15).setValue(approverName || UUID); // ApprovedBy
                sheet.getRange(targetRow, 16).setValue(timestamp);           // ApprovedAt
                if (remark) {
                    sheet.getRange(targetRow, 17).setValue(remark);          // Remark
                }

                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([UUID, timestamp, 'อัปเดตสถานะหนังสือรับรอง ' + data[i][1] + ' เป็น ' + status]);
                }

                return {
                    status: true,
                    msg: 'อัปเดตสถานะคำขอเป็น "' + status + '" สำเร็จ'
                };
            }
        }
        return { status: false, msg: 'ไม่พบรายการคำขอ' };
    } catch (error) {
        Logger.log('Error in updateLetterStatus: ' + error.message);
        return { status: false, msg: error.message };
    }
};

// -------------------------------------------------------------
// 5. GET LETTER STATISTICS (สถิติสำหรับแดชบอร์ด)
// -------------------------------------------------------------

function getLetterStatistics() {
    try {
        const sheet = getLetterSheet();
        const data = sheet.getDataRange().getValues();

        let total = 0;
        let pending = 0;
        let approved = 0;
        let rejected = 0;

        for (let i = 1; i < data.length; i++) {
            total++;
            const s = data[i][13];
            if (s === 'รอดำเนินการ') pending++;
            else if (s === 'อนุมัติแล้ว' || s === 'ออกเอกสารแล้ว') approved++;
            else if (s === 'ไม่อนุมัติ') rejected++;
        }

        return {
            total: total,
            pending: pending,
            approved: approved,
            rejected: rejected
        };
    } catch (error) {
        Logger.log('Error in getLetterStatistics: ' + error.message);
        return { total: 0, pending: 0, approved: 0, rejected: 0 };
    }
};
