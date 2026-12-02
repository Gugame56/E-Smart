/**
 * Employment Contract System - Backend Service
 * Google Apps Script backend for creating, managing and signing employment contracts
 */

function getContractSpreadsheet() {
    try {
        if (typeof SheetForm !== 'undefined' && SheetForm && SheetForm.toString().trim() !== '') {
            return SpreadsheetApp.openByUrl(SheetForm);
        }
    } catch (e) {
        Logger.log('Could not open SheetForm by URL: ' + e.message);
    }
    return typeof getMainSpreadsheet === 'function' ? getMainSpreadsheet() : SpreadsheetApp.getActiveSpreadsheet();
};

function getContractSheet() {
    const ss = getContractSpreadsheet();
    const sheetName = 'Contracts';
    let sheet = ss.getSheetByName(sheetName);
    const headers = [
        'ContractID', 'ContractNo', 'EmployeeUUID', 'EmployeeName', 'CitizenID', 
        'Address', 'Position', 'Department', 'ContractType', 'StartDate', 
        'EndDate', 'Salary', 'ProbationDays', 'WorkTime', 'PayDay', 
        'Status', 'EmployeeSigned', 'EmployeeSignedAt', 'EmployerSigned', 
        'EmployerSignedAt', 'CreatedAt', 'CreatedBy', 'Notes'
    ];

    if (!sheet) {
        sheet = ss.insertSheet(sheetName);
        sheet.appendRow(headers);
        sheet.setFrozenRows(1);
    }
    return sheet;
};

// -------------------------------------------------------------
// 1. SAVE / CREATE CONTRACT
// -------------------------------------------------------------

function saveContract(data, UUID) {
    try {
        const sheet = getContractSheet();
        const contractId = data.contractId || generateUUID();
        const now = new Date();
        const year = now.getFullYear();
        
        // Auto-generate Contract No if not provided
        let contractNo = data.contractNo;
        if (!contractNo) {
            const count = Math.max(1, sheet.getLastRow());
            contractNo = `CNTR-${year}/${String(count).padStart(4, '0')}`;
        }

        const row = [
            contractId,
            contractNo,
            data.employeeUUID || '',
            data.employeeName || '',
            data.citizenID || '',
            data.address || '',
            data.position || '',
            data.department || '',
            data.contractType || 'สัญญาจ้างพนักงานประจำ',
            data.startDate || '',
            data.endDate || 'ไม่มีกำหนด',
            Number(data.salary) || 0,
            Number(data.probationDays) || 0,
            data.workTime || 'จันทร์ - ศุกร์ 08:30 - 16:30 น.',
            data.payDay || 'สิ้นเดือน',
            data.status || 'มีผลบังคับใช้',
            data.employeeSigned ? 'true' : 'false',
            data.employeeSignedAt || '',
            'true', // Employer signed by default
            now,
            now,
            UUID || '',
            data.notes || ''
        ];

        sheet.appendRow(row);

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, now, 'สร้างสัญญาจ้าง ' + contractNo + ' สำหรับ ' + data.employeeName]);
        }

        return {
            status: true,
            msg: 'บันทึกสัญญาจ้างสำเร็จ',
            contractId: contractId,
            contractNo: contractNo
        };
    } catch (error) {
        Logger.log('Error in saveContract: ' + error.message);
        return {
            status: false,
            msg: 'เกิดข้อผิดพลาด: ' + error.message
        };
    }
};

// -------------------------------------------------------------
// 2. GET CONTRACTS
// -------------------------------------------------------------

function getContracts(userUUID) {
    try {
        const sheet = getContractSheet();
        const data = sheet.getDataRange().getValues();

        if (data.length <= 1) return { myContracts: [], allContracts: [] };

        const myContracts = [];
        const allContracts = [];

        for (let i = 1; i < data.length; i++) {
            const row = data[i];
            const item = {
                contractId: row[0],
                contractNo: row[1],
                employeeUUID: row[2],
                employeeName: row[3],
                citizenID: row[4],
                address: row[5],
                position: row[6],
                department: row[7],
                contractType: row[8],
                startDate: row[9],
                endDate: row[10],
                salary: row[11],
                probationDays: row[12],
                workTime: row[13],
                payDay: row[14],
                status: row[15] || 'มีผลบังคับใช้',
                employeeSigned: row[16] === 'true' || row[16] === true,
                employeeSignedAt: row[17] instanceof Date ? formatToDateThai(row[17]) : String(row[17] || ''),
                employerSigned: row[18] === 'true' || row[18] === true,
                employerSignedAt: row[19] instanceof Date ? formatToDateThai(row[19]) : String(row[19] || ''),
                createdAt: row[20] instanceof Date ? formatToDateThai(row[20]) : String(row[20] || ''),
                createdBy: row[21],
                notes: row[22]
            };

            if (row[2] === userUUID) {
                myContracts.push(item);
            }
            allContracts.push(item);
        }

        return {
            myContracts: myContracts,
            allContracts: allContracts
        };
    } catch (error) {
        Logger.log('Error in getContracts: ' + error.message);
        return { myContracts: [], allContracts: [] };
    }
};

// -------------------------------------------------------------
// 3. GET CONTRACT DETAIL
// -------------------------------------------------------------

function getContractDetail(contractId) {
    try {
        const sheet = getContractSheet();
        const data = sheet.getDataRange().getValues();

        for (let i = 1; i < data.length; i++) {
            const row = data[i];
            if (row[0] === contractId) {
                const now = new Date();
                const thaiMonths = [
                    'มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน',
                    'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'
                ];
                const contractDateStr = `${now.getDate()} ${thaiMonths[now.getMonth()]} พ.ศ. ${now.getFullYear() + 543}`;

                return {
                    status: true,
                    data: {
                        contractId: row[0],
                        contractNo: row[1],
                        employeeUUID: row[2],
                        employeeName: row[3],
                        citizenID: row[4],
                        address: row[5],
                        position: row[6],
                        department: row[7],
                        contractType: row[8],
                        startDate: row[9],
                        endDate: row[10],
                        salary: row[11],
                        probationDays: row[12],
                        workTime: row[13],
                        payDay: row[14],
                        status: row[15],
                        employeeSigned: row[16] === 'true' || row[16] === true,
                        employeeSignedAt: row[17] instanceof Date ? formatToDateThai(row[17]) : String(row[17] || ''),
                        employerSigned: row[18] === 'true' || row[18] === true,
                        employerSignedAt: row[19] instanceof Date ? formatToDateThai(row[19]) : String(row[19] || ''),
                        createdAt: row[20] instanceof Date ? formatToDateThai(row[20]) : String(row[20] || ''),
                        notes: row[22],
                        contractDateStr: contractDateStr,
                        agencyName: typeof AgencyName !== 'undefined' ? AgencyName : 'สำนักงานอิเล็กทรอนิกส์ E-Smart Office'
                    }
                };
            }
        }
        return { status: false, msg: 'ไม่พบสัญญาจ้างที่ระบุ' };
    } catch (error) {
        Logger.log('Error in getContractDetail: ' + error.message);
        return { status: false, msg: error.message };
    }
};

// -------------------------------------------------------------
// 4. SIGN CONTRACT BY EMPLOYEE (ลงนามสัญญาออนไลน์)
// -------------------------------------------------------------

function signContractByEmployee(contractId, UUID) {
    try {
        const sheet = getContractSheet();
        const data = sheet.getDataRange().getValues();
        const now = new Date();

        for (let i = 1; i < data.length; i++) {
            if (data[i][0] === contractId) {
                const targetRow = i + 1;
                sheet.getRange(targetRow, 16).setValue('มีผลบังคับใช้'); // Status
                sheet.getRange(targetRow, 17).setValue('true');          // EmployeeSigned
                sheet.getRange(targetRow, 18).setValue(now);             // EmployeeSignedAt

                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([UUID, now, 'พนักงานลงนามสัญญาจ้าง ' + data[i][1]]);
                }

                return {
                    status: true,
                    msg: 'ลงนามสัญญาจ้างเรียบร้อยแล้ว'
                };
            }
        }
        return { status: false, msg: 'ไม่พบสัญญาจ้าง' };
    } catch (error) {
        Logger.log('Error in signContractByEmployee: ' + error.message);
        return { status: false, msg: error.message };
    }
};

// -------------------------------------------------------------
// 5. UPDATE CONTRACT STATUS
// -------------------------------------------------------------

function updateContractStatus(contractId, status, UUID) {
    try {
        const sheet = getContractSheet();
        const data = sheet.getDataRange().getValues();

        for (let i = 1; i < data.length; i++) {
            if (data[i][0] === contractId) {
                const targetRow = i + 1;
                sheet.getRange(targetRow, 16).setValue(status);

                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([UUID, new Date(), 'เปลี่ยนสถานะสัญญาจ้าง ' + data[i][1] + ' เป็น ' + status]);
                }
                return { status: true, msg: 'อัปเดตสถานะสัญญาเป็น "' + status + '" สำเร็จ' };
            }
        }
        return { status: false, msg: 'ไม่พบสัญญาจ้าง' };
    } catch (error) {
        return { status: false, msg: error.message };
    }
};

// -------------------------------------------------------------
// 6. CONTRACT KPI STATISTICS
// -------------------------------------------------------------

function getContractStatistics() {
    try {
        const sheet = getContractSheet();
        const data = sheet.getDataRange().getValues();

        let total = 0;
        let active = 0;
        let pendingSign = 0;
        let expired = 0;

        for (let i = 1; i < data.length; i++) {
            total++;
            const s = data[i][15];
            const signed = data[i][16] === 'true' || data[i][16] === true;

            if (s === 'สิ้นสุดสัญญา' || s === 'ยกเลิก') {
                expired++;
            } else if (!signed) {
                pendingSign++;
            } else {
                active++;
            }
        }

        return {
            total: total,
            active: active,
            pendingSign: pendingSign,
            expired: expired
        };
    } catch (error) {
        Logger.log('Error in getContractStatistics: ' + error.message);
        return { total: 0, active: 0, pendingSign: 0, expired: 0 };
    }
};
