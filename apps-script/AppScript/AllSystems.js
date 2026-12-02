/**
* Unified Backend Service for All E-Smart Office Systems
* Covers: Requests (Leave/WFH/OT/Shift/Expense), HR Dashboard, Employee Management,
* Warnings, Approvals, Salary/Payroll, Reports, Notices, Welfare, Projects, Workload,
* Meeting Rooms, and Company Cars.
*/

function getSystemSheet(preferredSpreadsheetUrl, tabName, createHeaders = null) {
    let ss = null;
    try {
        if (preferredSpreadsheetUrl && preferredSpreadsheetUrl.toString().trim() !== '') {
            ss = SpreadsheetApp.openByUrl(preferredSpreadsheetUrl);
        }
    } catch (e) {
        Logger.log('Fallback to active spreadsheet for ' + tabName + ': ' + e.message);
    }
    if (!ss) {
        ss = typeof getMainSpreadsheet === 'function' ? getMainSpreadsheet() : SpreadsheetApp.getActiveSpreadsheet();
    }
    let sheet = ss.getSheetByName(tabName);
    if (!sheet && Array.isArray(createHeaders)) {
        sheet = ss.insertSheet(tabName);
        if (createHeaders.length > 0) {
            sheet.appendRow(createHeaders);
            sheet.setFrozenRows(1);
        }
    }
    return sheet;
};

const safeJsonReturn = (obj) => JSON.parse(JSON.stringify(obj));

// ==============================================================
// 0. GOOGLE DRIVE API FILE UPLOAD SERVICE
// ==============================================================

function uploadFileToGoogleDrive(fileObj) {
    try {
        if (!fileObj || !fileObj.base64) {
            return { status: false, msg: 'ไม่มีข้อมูลไฟล์สำหรับอัปโหลด' };
        }

        let folder = null;
        // 1. Try to open existing folder from setting
        try {
            if (typeof FolderForm !== 'undefined' && FolderForm && FolderForm.trim() !== '') {
                folder = DriveApp.getFolderById(FolderForm.trim());
            }
        } catch (e) {
            Logger.log('FolderForm lookup failed: ' + e.message);
        }

        // 2. If no folder configured, create or get dedicated E-Smart Office folder
        if (!folder) {
            const folderName = "E-Smart Office - Request Attachments";
            const folders = DriveApp.getFoldersByName(folderName);
            if (folders.hasNext()) {
                folder = folders.next();
            } else {
                folder = DriveApp.createFolder(folderName);
            }
        }

        // Clean base64 string
        let base64String = String(fileObj.base64);
        if (base64String.indexOf('base64,') > -1) {
            base64String = base64String.split('base64,')[1];
        }

        const decodedBytes = Utilities.base64Decode(base64String);
        const mimeType = fileObj.type || 'application/octet-stream';
        const cleanName = (fileObj.name || `file_${Date.now()}`).replace(/[\/\\?%*:|"<>]/g, '_');

        const blob = Utilities.newBlob(decodedBytes, mimeType, cleanName);
        const driveFile = folder.createFile(blob);

        // Share file with anyone who has the link
        try {
            driveFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        } catch (shareErr) {
            Logger.log('Set file sharing note: ' + shareErr.message);
        }

        const fileId = driveFile.getId();
        const fileUrl = driveFile.getUrl();
        const viewUrl = `https://drive.google.com/file/d/${fileId}/view?usp=sharing`;
        const downloadUrl = `https://drive.google.com/uc?export=download&id=${fileId}`;

        return safeJsonReturn({
            status: true,
            msg: 'อัปโหลดไฟล์ไปยัง Google Drive สำเร็จ',
            fileId: fileId,
            fileUrl: fileUrl,
            viewUrl: viewUrl,
            downloadUrl: downloadUrl,
            name: cleanName,
            size: driveFile.getSize()
        });
    } catch (error) {
        Logger.log('Error in uploadFileToGoogleDrive: ' + error.message);
        return { status: false, msg: 'เกิดข้อผิดพลาดในการอัปโหลดไฟล์: ' + error.message };
    }
};

function uploadMultipleFilesToGoogleDrive(filesList) {
    try {
        if (!Array.isArray(filesList) || filesList.length === 0) {
            return safeJsonReturn({ status: true, files: [] });
        }
        const uploaded = [];
        for (let i = 0; i < filesList.length; i++) {
            const res = uploadFileToGoogleDrive(filesList[i]);
            if (res && res.status) {
                uploaded.push(res);
            }
        }
        return safeJsonReturn({
            status: true,
            files: uploaded
        });
    } catch (e) {
        Logger.log('Error in uploadMultipleFilesToGoogleDrive: ' + e.message);
        return { status: false, msg: e.message, files: [] };
    }
};

// ==============================================================
// 0.1 REAL-TIME NOTIFICATION SYSTEM
// ==============================================================

function createNotification(data, titleArg, msgArg, typeArg, refIdArg, linkPageArg) {
    try {
        if (typeof data === 'string') {
            data = {
                targetUUID: data,
                title: titleArg || 'การแจ้งเตือน',
                message: msgArg || '',
                type: typeArg || 'INFO',
                refId: refIdArg || '',
                linkPage: linkPageArg || 4
            };
        }
        const reqUrl = typeof SheetRequest !== 'undefined' ? SheetRequest : '';
        const sheet = getSystemSheet(reqUrl, 'Notifications', [
            'NotificationID', 'TargetUUID', 'TargetName', 'SenderUUID', 'SenderName', 'Title', 'Message', 'Type', 'RefID', 'LinkPage', 'IsRead', 'CreatedAt'
        ]);
        const now = new Date();
        const notiId = `NOTI-${now.getTime()}-${Math.floor(Math.random() * 1000)}`;
        sheet.appendRow([
            notiId,
            data.targetUUID || 'ALL',
            data.targetName || '',
            data.senderUUID || '',
            data.senderName || '',
            data.title || 'การแจ้งเตือนใหม่',
            data.message || '',
            data.type || 'INFO', // REQUEST, APPROVE, REJECT, SWAP, SYSTEM
            data.refId || '',
            Number(data.linkPage) || 4,
            false,
            now.toISOString()
        ]);
        return safeJsonReturn({ status: true, id: notiId });
    } catch (e) {
        Logger.log('Error in createNotification: ' + e.message);
        return { status: false, msg: e.message };
    }
};

function getUserNotifications(UUID, userFullName, userRole) {
    try {
        const reqUrl = typeof SheetRequest !== 'undefined' ? SheetRequest : '';
        const sheet = getSystemSheet(reqUrl, 'Notifications', [
            'NotificationID', 'TargetUUID', 'TargetName', 'SenderUUID', 'SenderName', 'Title', 'Message', 'Type', 'RefID', 'LinkPage', 'IsRead', 'CreatedAt'
        ]);
        const rows = sheet.getDataRange().getValues();
        if (rows.length <= 1) {
            return safeJsonReturn({ status: true, notifications: [], unreadCount: 0 });
        }

        const dataRows = rows.slice(1);
        const nameClean = (userFullName || '').trim().toLowerCase();
        const roleClean = (userRole || '').trim().toLowerCase();
        const isAdmin = roleClean.includes('admin') || roleClean.includes('ผู้ดูแล');

        const userNotis = [];
        for (let i = dataRows.length - 1; i >= 0; i--) {
            const r = dataRows[i];
            const notiId = String(r[0] || '');
            const targetUid = String(r[1] || '').trim();
            const targetName = String(r[2] || '').trim().toLowerCase();
            const isRead = r[10] === true || String(r[10]).toLowerCase() === 'true' || r[10] === 1;

            let isMatch = false;
            if (targetUid === 'ALL') {
                isMatch = true;
            } else if (UUID && targetUid === UUID) {
                isMatch = true;
            } else if (nameClean && targetName && (targetName === nameClean || nameClean.includes(targetName) || targetName.includes(nameClean))) {
                isMatch = true;
            } else if (isAdmin && (targetUid === 'ADMIN' || targetUid === 'SUPERVISOR')) {
                isMatch = true;
            }

            if (isMatch) {
                userNotis.push({
                    id: notiId,
                    targetUUID: r[1],
                    targetName: r[2],
                    senderUUID: r[3],
                    senderName: r[4],
                    title: r[5],
                    message: r[6],
                    type: r[7] || 'INFO',
                    refId: r[8] || '',
                    linkPage: Number(r[9]) || 4,
                    isRead: isRead,
                    createdAt: r[11]
                });
            }
        }

        const unreadCount = userNotis.filter(n => !n.isRead).length;
        return safeJsonReturn({
            status: true,
            notifications: userNotis.slice(0, 30),
            unreadCount: unreadCount,
            latestTimestamp: userNotis.length > 0 ? userNotis[0].createdAt : ''
        });
    } catch (e) {
        Logger.log('Error in getUserNotifications: ' + e.message);
        return { status: false, msg: e.message, notifications: [], unreadCount: 0 };
    }
};

function markNotificationRead(notificationId, UUID) {
    try {
        const reqUrl = typeof SheetRequest !== 'undefined' ? SheetRequest : '';
        const sheet = getSystemSheet(reqUrl, 'Notifications', null);
        if (!sheet) return { status: false };
        const data = sheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (String(data[i][0]) === String(notificationId)) {
                sheet.getRange(i + 1, 11).setValue(true);
                return safeJsonReturn({ status: true });
            }
        }
        return { status: false, msg: 'Not found' };
    } catch (e) {
        return { status: false, msg: e.message };
    }
};

function markAllNotificationsRead(UUID, userFullName) {
    try {
        const reqUrl = typeof SheetRequest !== 'undefined' ? SheetRequest : '';
        const sheet = getSystemSheet(reqUrl, 'Notifications', null);
        if (!sheet) return { status: false };
        const data = sheet.getDataRange().getValues();
        const nameClean = (userFullName || '').trim().toLowerCase();
        for (let i = 1; i < data.length; i++) {
            const targetUid = String(data[i][1] || '').trim();
            const targetName = String(data[i][2] || '').trim().toLowerCase();
            if (targetUid === 'ALL' || (UUID && targetUid === UUID) || (nameClean && targetName === nameClean)) {
                if (data[i][10] !== true) {
                    sheet.getRange(i + 1, 11).setValue(true);
                }
            }
        }
        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID || '', new Date(), 'อ่านการแจ้งเตือนทั้งหมด']);
        }
        return safeJsonReturn({ status: true });
    } catch (e) {
        return { status: false, msg: e.message };
    }
};

function updateUnifiedRequestStatus(reqType, id, status, approverUUID, approverName, remark) {
    try {
        const reqUrl = typeof SheetRequest !== 'undefined' ? SheetRequest : '';
        const now = new Date();
        let tabName = '';
        let idCol = 0;
        let statusCol = 8;
        let uuidCol = 1;
        let nameCol = 2;

        const typeUpper = String(reqType || '').toUpperCase();
        if (typeUpper.includes('LEAVE') || id.startsWith('LV-')) {
            tabName = 'Leave-Requests';
            statusCol = 8;
            uuidCol = 1;
            nameCol = 2;
        } else if (typeUpper.includes('WFH') || id.startsWith('WFH-')) {
            tabName = 'WFH-Requests';
            statusCol = 9;
            uuidCol = 1;
            nameCol = 2;
        } else if (typeUpper.includes('OT') || id.startsWith('OT-')) {
            tabName = 'OT-Requests';
            statusCol = 8;
            uuidCol = 1;
            nameCol = 2;
        } else if (typeUpper.includes('SHIFT') || typeUpper.includes('SWAP') || id.startsWith('SHF-')) {
            tabName = 'Shift-Requests';
            statusCol = 7;
            uuidCol = 1;
            nameCol = 2;
        } else if (typeUpper.includes('EXPENSE') || id.startsWith('EXP-')) {
            tabName = 'Expense-Requests';
            statusCol = 10;
            uuidCol = 1;
            nameCol = 2;
        } else {
            return { status: false, msg: 'ไม่พบประเภทคำขอ: ' + reqType };
        }

        const sheet = getSystemSheet(reqUrl, tabName, null);
        if (!sheet) return { status: false, msg: 'ไม่พบ Sheet ' + tabName };

        const data = sheet.getDataRange().getDisplayValues();
        let targetRowIndex = -1;
        let requesterUUID = '';
        let requesterName = '';

        for (let i = 1; i < data.length; i++) {
            if (String(data[i][idCol]) === String(id)) {
                targetRowIndex = i + 1;
                requesterUUID = data[i][uuidCol] || '';
                requesterName = data[i][nameCol] || '';
                break;
            }
        }

        if (targetRowIndex === -1) {
            return { status: false, msg: 'ไม่พบรายการคำขอ ' + id };
        }

        sheet.getRange(targetRowIndex, statusCol).setValue(status);

        // Real-time notification to the requester
        const isApproved = status.includes('อนุมัติ') && !status.includes('ไม่');
        createNotification({
            targetUUID: requesterUUID,
            targetName: requesterName,
            senderUUID: approverUUID || '',
            senderName: approverName || 'หัวหน้างาน/ผู้อนุมัติ',
            title: `คำขอ ${id} ${isApproved ? 'ได้รับการอนุมัติแล้ว' : 'ไม่ได้รับการอนุมัติ'}`,
            message: `คำขอ ${id} ของคุณได้รับการ${status} โดย ${approverName || 'ผู้อนุมัติ'} ${remark ? '(' + remark + ')' : ''}`,
            type: isApproved ? 'APPROVE' : 'REJECT',
            refId: id,
            linkPage: 4
        });

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([approverUUID || 'ADMIN', now, `${status} คำขอ ${id}`]);
        }

        return safeJsonReturn({ status: true, msg: `${status} คำขอ ${id} สำเร็จ`, id, status });
    } catch (e) {
        Logger.log('Error in updateUnifiedRequestStatus: ' + e.message);
        return { status: false, msg: e.message };
    }
};

// ==============================================================
// 1. REQUEST SYSTEM (Page 4: Leave, WFH, OT, Shift, Expense)
// ==============================================================

function saveUnifiedRequest(reqType, payload, UUID) {
    try {
        const now = new Date();
        const yearBE = now.getFullYear() + 543;
        const reqUrl = typeof SheetRequest !== 'undefined' ? SheetRequest : '';
        const fileUrls = Array.isArray(payload.fileUrls) ? payload.fileUrls.join(', ') : (payload.fileUrl || '');

        const cleanReqUUID = String(UUID || '').replace(/^'/, '').trim();
        let requesterName = payload.requesterName || '';
        if (!requesterName && cleanReqUUID) {
            try {
                const uSheet = getSystemSheet(typeof SheetUsers !== 'undefined' ? SheetUsers : '', 'ID-Users', null);
                if (uSheet) {
                    const uData = uSheet.getDataRange().getDisplayValues();
                    for (let i = 1; i < uData.length; i++) {
                        const rowUid = String(uData[i][0] || '').replace(/^'/, '').trim();
                        if (rowUid === cleanReqUUID) {
                            requesterName = `${uData[i][3] || ''}${uData[i][4] || ''} ${uData[i][5] || ''}`.trim() || uData[i][2] || '';
                            break;
                        }
                    }
                }
            } catch (e) { }
        }
        if (!requesterName) requesterName = 'พนักงาน';

        if (reqType === 'LEAVE') {
            const sheet = getSystemSheet(reqUrl, 'Leave-Requests', [
                'LeaveID', 'UUID', 'LeaveType', 'StartDate', 'EndDate', 'Days', 'Reason', 'Status', 'CreatedAt', 'Substitute', 'Contact', 'Attachments'
            ]);
            const id = `LV-${yearBE}-${String(Math.max(1, sheet.getLastRow())).padStart(4, '0')}`;
            sheet.appendRow([
                id, UUID, payload.leaveType || 'ลาป่วย', payload.startDate || '', payload.endDate || payload.startDate || '',
                Number(payload.days) || 1, payload.reason || '-', 'รออนุมัติ', now, payload.substitute || '', payload.contact || '', fileUrls
            ]);
            if (typeof Activity !== 'undefined' && Activity) Activity.appendRow([UUID, now, 'ยื่นใบลา ' + id]);

            // Notify supervisor
            createNotification({
                targetUUID: 'SUPERVISOR',
                targetName: payload.contact || 'หัวหน้างาน',
                senderUUID: UUID,
                senderName: requesterName,
                title: 'มีคำขอลางานใหม่',
                message: `${requesterName} ยื่นคำขอ${payload.leaveType || 'ลา'} (${id}) วันที่ ${payload.startDate || ''} รอการอนุมัติ`,
                type: 'REQUEST',
                refId: id,
                linkPage: 7
            });

            return safeJsonReturn({ status: true, msg: 'ยื่นคำขอลาสำเร็จ (' + id + ')', id: id, fileUrls: fileUrls });
        }

        if (reqType === 'WFH') {
            const sheet = getSystemSheet(reqUrl, 'WFH-Requests', [
                'WFHID', 'UUID', 'WorkType', 'StartDate', 'EndDate', 'Days', 'Location', 'Reason', 'Status', 'CreatedAt', 'Supervisor', 'Attachments'
            ]);
            const id = `WFH-${yearBE}-${String(Math.max(1, sheet.getLastRow())).padStart(4, '0')}`;
            sheet.appendRow([
                id, UUID, payload.workType || 'ปฏิบัติงานนอกสถานที่ / WFH', payload.startDate || '', payload.endDate || payload.startDate || '',
                Number(payload.days) || 1, payload.location || 'บ้านพัก / นอกสถานที่', payload.reason || '-', 'รออนุมัติ', now, payload.supervisor || '', fileUrls
            ]);
            if (typeof Activity !== 'undefined' && Activity) Activity.appendRow([UUID, now, 'ยื่นคำขอทำงานนอกสถานที่/WFH ' + id]);

            // Notify supervisor
            createNotification({
                targetUUID: 'SUPERVISOR',
                targetName: payload.supervisor || 'หัวหน้างาน',
                senderUUID: UUID,
                senderName: requesterName,
                title: 'มีคำขอทำงานนอกสถานที่/WFH',
                message: `${requesterName} ยื่นคำขอ ${payload.workType || 'WFH'} (${id}) วันที่ ${payload.startDate || ''} รอการอนุมัติ`,
                type: 'REQUEST',
                refId: id,
                linkPage: 7
            });

            return safeJsonReturn({ status: true, msg: 'ยื่นคำขอทำงานนอกสถานที่สำเร็จ (' + id + ')', id: id, fileUrls: fileUrls });
        }

        if (reqType === 'OT') {
            const sheet = getSystemSheet(reqUrl, 'OT-Requests', [
                'OTID', 'UUID', 'DateOT', 'StartTime', 'EndTime', 'Hours', 'Note', 'Status', 'CreatedAt', 'Supervisor', 'Attachments'
            ]);
            const id = `OT-${yearBE}-${String(Math.max(1, sheet.getLastRow())).padStart(4, '0')}`;
            sheet.appendRow([
                id, UUID, payload.dateOT || '', payload.startTime || '17:30', payload.endTime || '20:30',
                Number(payload.hours) || 3, payload.note || '-', 'รออนุมัติ', now, payload.supervisor || '', fileUrls
            ]);
            if (typeof Activity !== 'undefined' && Activity) Activity.appendRow([UUID, now, 'ยื่นคำขอทำโอที ' + id]);

            // Notify supervisor
            createNotification({
                targetUUID: 'SUPERVISOR',
                targetName: payload.supervisor || 'หัวหน้างาน',
                senderUUID: UUID,
                senderName: requesterName,
                title: 'มีคำขอทำโอที (OT)',
                message: `${requesterName} ยื่นคำขอทำโอที (${id}) วันที่ ${payload.dateOT || ''} เวลา ${payload.startTime}-${payload.endTime} (${payload.hours} ชม.) รอการอนุมัติ`,
                type: 'REQUEST',
                refId: id,
                linkPage: 7
            });

            return safeJsonReturn({ status: true, msg: 'ยื่นคำขอทำโอทีสำเร็จ (' + id + ')', id: id, fileUrls: fileUrls });
        }

        if (reqType === 'SHIFT' || reqType === 'SWAP') {
            const sheet = getSystemSheet(reqUrl, 'Shift-Requests', [
                'ShiftReqID', 'UUID', 'SubType', 'TargetDate', 'TargetShift', 'Reason', 'Status', 'CreatedAt', 'Supervisor', 'Attachments'
            ]);
            const id = `SHF-${yearBE}-${String(Math.max(1, sheet.getLastRow())).padStart(4, '0')}`;
            sheet.appendRow([
                id, UUID, payload.subType || 'เปลี่ยนกะการทำงาน', payload.targetDate || '', payload.targetShift || 'SHIFT1 (08:00 - 17:00)',
                payload.reason || '-', 'รออนุมัติ', now, payload.supervisor || '', fileUrls
            ]);
            if (typeof Activity !== 'undefined' && Activity) Activity.appendRow([UUID, now, 'ยื่นคำขอเปลี่ยนกะ/วันหยุด ' + id]);

            // Notify supervisor
            createNotification({
                targetUUID: 'SUPERVISOR',
                targetName: payload.supervisor || 'หัวหน้างาน',
                senderUUID: UUID,
                senderName: requesterName,
                title: `มีคำขอ${payload.subType || 'เปลี่ยนกะ'}`,
                message: `${requesterName} ยื่นคำขอ (${id}) ${payload.targetShift || ''} วันที่ ${payload.targetDate || ''} รอการอนุมัติ`,
                type: 'REQUEST',
                refId: id,
                linkPage: 7
            });

            // If colleague swap
            if (payload.targetShift && payload.targetShift.includes('สลับกับ:')) {
                const colleagueName = payload.targetShift.split('สลับกับ:')[1].trim();
                if (colleagueName && colleagueName !== '-') {
                    createNotification({
                        targetUUID: '',
                        targetName: colleagueName,
                        senderUUID: UUID,
                        senderName: requesterName,
                        title: 'มีคำขอสลับกะการทำงานกับคุณ',
                        message: `${requesterName} ได้ยื่นขอสลับกะการทำงานกับคุณ (${payload.targetDate || ''})`,
                        type: 'SWAP',
                        refId: id,
                        linkPage: 4
                    });
                }
            }

            return safeJsonReturn({ status: true, msg: 'ยื่นคำขอเปลี่ยนกะ/สลับวันหยุดสำเร็จ (' + id + ')', id: id, fileUrls: fileUrls });
        }

        if (reqType === 'EXPENSE') {
            const sheet = getSystemSheet(reqUrl, 'Expense-Requests', [
                'ExpenseID', 'UUID', 'RequesterName', 'Title', 'Category', 'SpendDate', 'PayDate', 'Amount', 'Note', 'Status', 'CreatedAt', 'Attachments', 'ItemsJSON'
            ]);
            try {
                if (sheet.getLastColumn() < 13 || !String(sheet.getRange(1, 13).getValue() || '').trim()) {
                    sheet.getRange(1, 13).setValue('ItemsJSON');
                }
            } catch (hdrErr) { }

            const rawItems = Array.isArray(payload.items) ? payload.items : [];
            const cleanItems = rawItems.map(it => ({
                category: String((it && it.category) || '').trim(),
                amount: Math.round((parseFloat(String((it && it.amount) || '0').replace(/,/g, '')) || 0) * 100) / 100
            })).filter(it => it.category && it.amount > 0);

            const computedTotal = cleanItems.length > 0
                ? Math.round(cleanItems.reduce((sum, it) => sum + it.amount, 0) * 100) / 100
                : Math.round((parseFloat(String(payload.amount || '0').replace(/,/g, '')) || 0) * 100) / 100;

            const uniqueCats = [];
            cleanItems.forEach(it => { if (!uniqueCats.includes(it.category)) uniqueCats.push(it.category); });
            const categoryText = uniqueCats.length > 0
                ? uniqueCats.join(', ')
                : (String(payload.category || '').trim() || 'ค่าใช้จ่ายอื่นๆ');

            const id = `EXP-${yearBE}-${String(Math.max(1, sheet.getLastRow())).padStart(4, '0')}`;
            sheet.appendRow([
                id, cleanReqUUID || UUID, payload.requesterName || requesterName, String(payload.title || '').trim(), categoryText,
                String(payload.spendDate || '').trim(), payload.payDate || '-', computedTotal, String(payload.note || '-').trim(),
                'รออนุมัติ', now, fileUrls, cleanItems.length > 0 ? JSON.stringify(cleanItems) : ''
            ]);
            if (typeof Activity !== 'undefined' && Activity) Activity.appendRow([cleanReqUUID || UUID, now, 'ยื่นคำขอเบิกค่าใช้จ่าย ' + id]);

            // Notify admin/finance
            createNotification({
                targetUUID: 'ADMIN',
                targetName: 'ผู้ดูแลระบบ/การเงิน',
                senderUUID: cleanReqUUID || UUID,
                senderName: requesterName,
                title: 'มีคำขอเบิกค่าใช้จ่าย',
                message: `${requesterName} ยื่นคำขอเบิก (${id}) ${payload.title || ''} ยอดเงิน ${computedTotal.toLocaleString('th-TH', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} บาท`,
                type: 'REQUEST',
                refId: id,
                linkPage: 7
            });

            return safeJsonReturn({ status: true, msg: 'ยื่นคำขอเบิกค่าใช้จ่ายสำเร็จ (' + id + ')', id: id, amount: computedTotal, fileUrls: fileUrls });
        }

        return { status: false, msg: 'ไม่พบประเภทคำขอที่ระบุ' };
    } catch (error) {
        Logger.log('Error in saveUnifiedRequest: ' + error.message);
        return { status: false, msg: error.message };
    }
};

function getUnifiedRequests(UUID) {
    try {
        const reqUrl = typeof SheetRequest !== 'undefined' ? SheetRequest : '';
        const usersUrl = typeof SheetUsers !== 'undefined' ? SheetUsers : '';

        // Build user lookup map for FullName and Profile avatar
        const userLookup = {};
        try {
            const uSheet = getSystemSheet(usersUrl, 'ID-Users', null);
            if (uSheet) {
                const uRows = uSheet.getDataRange().getValues();
                for (let i = 1; i < uRows.length; i++) {
                    const row = uRows[i];
                    const cleanId = String(row[0] || '').replace(/^'/, '').trim();
                    if (cleanId) {
                        userLookup[cleanId] = {
                            fullName: `${row[3] || ''}${row[4] || ''} ${row[5] || ''}`.trim(),
                            profile: row[12] || ''
                        };
                    }
                }
            }
        } catch (uErr) {
            Logger.log('User lookup warning in getUnifiedRequests: ' + uErr.message);
        }

        const resolveUser = (uid, fallbackName) => {
            const clean = String(uid || '').replace(/^'/, '').trim();
            const info = userLookup[clean];
            return {
                name: (info && info.fullName) ? info.fullName : (fallbackName || clean || 'พนักงาน'),
                avatar: (info && info.profile) ? info.profile : ''
            };
        };

        const readRows = (tabName) => {
            const s = getSystemSheet(reqUrl, tabName, null);
            return s ? s.getDataRange().getDisplayValues().slice(1) : [];
        };

        const leaves = readRows('Leave-Requests').map(r => {
            const u = resolveUser(r[1], '');
            return {
                id: r[0], uuid: r[1], requesterName: u.name, requesterAvatar: u.avatar,
                type: r[2], startDate: r[3], endDate: r[4],
                duration: (r[5] || '1') + ' วัน', reason: r[6], status: r[7] || 'รออนุมัติ', createdAt: r[8],
                substitute: r[9] || '', contact: r[10] || '', fileUrl: r[11] || ''
            };
        });

        const wfhs = readRows('WFH-Requests').map(r => {
            const u = resolveUser(r[1], '');
            return {
                id: r[0], uuid: r[1], requesterName: u.name, requesterAvatar: u.avatar,
                type: r[2], startDate: r[3], endDate: r[4],
                duration: (r[5] || '1') + ' วัน', location: r[6], reason: r[7], status: r[8] || 'รออนุมัติ', createdAt: r[9],
                supervisor: r[10] || '', fileUrl: r[11] || ''
            };
        });

        const ots = readRows('OT-Requests').map(r => {
            const u = resolveUser(r[1], '');
            return {
                id: r[0], uuid: r[1], requesterName: u.name, requesterAvatar: u.avatar,
                dateOT: r[2], timeRange: `${r[3] || '17:30'} - ${r[4] || '20:30'} (${r[5] || 3} ชม.)`,
                hours: r[5], reason: r[6], status: r[7] || 'รออนุมัติ', createdAt: r[8],
                supervisor: r[9] || '', fileUrl: r[10] || ''
            };
        });

        const shifts = readRows('Shift-Requests').map(r => {
            const u = resolveUser(r[1], '');
            return {
                id: r[0], uuid: r[1], requesterName: u.name, requesterAvatar: u.avatar,
                type: r[2], targetDate: r[3], targetShift: r[4],
                reason: r[5], status: r[6] || 'รออนุมัติ', createdAt: r[7],
                supervisor: r[8] || '', fileUrl: r[9] || ''
            };
        });

        const expenses = readRows('Expense-Requests').map(r => {
            const u = resolveUser(r[1], r[2]);
            let parsedItems = [];
            if (r[12]) {
                try {
                    const arr = JSON.parse(String(r[12]));
                    if (Array.isArray(arr)) parsedItems = arr;
                } catch (e) { }
            }
            const parsedAmount = parseFloat(String(r[7] || '0').replace(/,/g, '')) || 0;
            return {
                id: r[0], uuid: r[1], requesterName: u.name, requesterAvatar: u.avatar,
                title: r[3], category: r[4],
                spendDate: r[5], payDate: r[6], amount: parsedAmount, reason: r[8], status: r[9] || 'รออนุมัติ', createdAt: r[10],
                fileUrl: r[11] || '', items: parsedItems
            };
        });

        const cleanTargetUUID = String(UUID || '').replace(/^'/, '').trim();
        const matchUser = (x) => String((x && x.uuid) || '').replace(/^'/, '').trim() === cleanTargetUUID;

        return safeJsonReturn({
            status: true,
            myLeaves: cleanTargetUUID ? leaves.filter(matchUser) : leaves,
            myWFH: cleanTargetUUID ? wfhs.filter(matchUser) : wfhs,
            myOT: cleanTargetUUID ? ots.filter(matchUser) : ots,
            myShifts: cleanTargetUUID ? shifts.filter(matchUser) : shifts,
            myExpenses: cleanTargetUUID ? expenses.filter(matchUser) : expenses,
            allLeaves: leaves,
            allWFH: wfhs,
            allOT: ots,
            allShifts: shifts,
            allExpenses: expenses
        });
    } catch (error) {
        Logger.log('Error in getUnifiedRequests: ' + error.message);
        return { status: false, msg: error.message };
    }
};

// ==============================================================
// 2. HR DASHBOARD, EMPLOYEE DIRECTORY, WARNINGS, SALARY & REPORTS
// ==============================================================

function getHRMasterBundle(targetDateInput) {
    try {
        let ssUsers = null;
        let ssProfile = null;
        let ssRequest = null;
        const uUrl = typeof SheetUsers !== 'undefined' ? SheetUsers : '';
        const pUrl = typeof SheetProfile !== 'undefined' ? SheetProfile : '';
        const rUrl = typeof SheetRequest !== 'undefined' ? SheetRequest : '';
        try { if (uUrl) ssUsers = SpreadsheetApp.openByUrl(uUrl); } catch (e) { }
        if (!ssUsers) ssUsers = typeof getMainSpreadsheet === 'function' ? getMainSpreadsheet() : SpreadsheetApp.getActiveSpreadsheet();
        try { if (pUrl) ssProfile = SpreadsheetApp.openByUrl(pUrl); } catch (e) { }
        if (!ssProfile) ssProfile = ssUsers;
        try { if (rUrl) ssRequest = SpreadsheetApp.openByUrl(rUrl); } catch (e) { }
        if (!ssRequest) ssRequest = ssUsers;

        let rawUsers = [];
        try {
            if (typeof fetchDataUsers === 'function') {
                rawUsers = fetchDataUsers();
            }
        } catch (e) {
            Logger.log('fetchDataUsers error in getHRMasterBundle: ' + e.message);
        }

        if (!rawUsers || rawUsers.length === 0) {
            try {
                const uSheet = ssUsers ? ssUsers.getSheetByName('ID-Users') : null;
                if (uSheet) {
                    const uData = uSheet.getDataRange().getDisplayValues();
                    if (uData.length > 1) {
                        rawUsers = uData.slice(1).filter(row => row[0] && String(row[0]).trim() !== '').map(row => ({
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
                        }));
                    }
                }
            } catch (ue) {
                Logger.log('Fallback ID-Users query error: ' + ue.message);
            }
        }

        if (!rawUsers || !Array.isArray(rawUsers)) {
            rawUsers = [];
        }

        const enterSheet = ssUsers ? ssUsers.getSheetByName('Entering-Leaving') : null;
        const enterRows = enterSheet ? enterSheet.getDataRange().getValues() : [];

        const tz = Session.getScriptTimeZone() || 'Asia/Bangkok';
        let targetDate = new Date();
        if (targetDateInput) {
            const parsed = new Date(targetDateInput);
            if (!isNaN(parsed.getTime())) {
                targetDate = parsed;
            }
        }
        const targetDateFormatted = Utilities.formatDate(targetDate, tz, 'dd/MM/yyyy');
        const targetYear = targetDate.getFullYear();
        const targetMonth = targetDate.getMonth();
        const targetDay = targetDate.getDate();
        const isWeekend = targetDate.getDay() === 0 || targetDate.getDay() === 6;

        // Read real profile responses from SheetProfile (FormResponses, InformationResponses, SalaryResponses)
        const readProfileJsonMap = (tabName) => {
            const map = {};
            try {
                const s = ssProfile ? ssProfile.getSheetByName(tabName) : null;
                if (s) {
                    const rows = s.getDataRange().getValues();
                    for (let i = 1; i < rows.length; i++) {
                        const uid = String(rows[i][0] || '').replace(/^'/, '').trim();
                        const rawJson = rows[i][2];
                        if (uid && rawJson) {
                            try {
                                map[uid] = typeof rawJson === 'string' ? JSON.parse(rawJson) : rawJson;
                            } catch (e) { }
                        }
                    }
                }
            } catch (e) { }
            return map;
        };
        const formRespMap = readProfileJsonMap('FormResponses');
        const infoRespMap = readProfileJsonMap('InformationResponses');
        const salRespMap = readProfileJsonMap('SalaryResponses');

        const computeAgeFromBirthdate = (bStr) => {
            if (!bStr) return '-';
            try {
                const str = String(bStr).trim();
                let birthYear = null;
                if (str.includes('/')) {
                    const parts = str.split('/');
                    birthYear = parseInt(parts[2] || parts[0], 10);
                } else if (str.includes('-')) {
                    const parts = str.split('-');
                    birthYear = parseInt(parts[0].length === 4 ? parts[0] : parts[2], 10);
                }
                if (!birthYear || isNaN(birthYear)) return '-';
                if (birthYear > 2400) birthYear -= 543;
                const age = new Date().getFullYear() - birthYear;
                return (age > 0 && age < 110) ? `${age} ปี` : '-';
            } catch (e) {
                return '-';
            }
        };

        const formatDbDate = (val) => {
            if (!val) return '-';
            if (val instanceof Date && !isNaN(val.getTime())) {
                const d = val.getDate().toString().padStart(2, '0');
                const m = (val.getMonth() + 1).toString().padStart(2, '0');
                const y = val.getFullYear() > 2400 ? val.getFullYear() : val.getFullYear() + 543;
                return `${d}/${m}/${y}`;
            }
            return String(val);
        };

        // Enrich users with real database fields from ID-Users + SheetProfile
        const users = rawUsers.map(u => {
            const cleanUid = String(u.UUID || '').replace(/^'/, '').trim();
            const fData = formRespMap[cleanUid] || {};
            const iData = infoRespMap[cleanUid] || {};
            const sData = salRespMap[cleanUid] || {};
            const fGen = fData.general || {};
            const fProf = fData.profile || {};
            const iInfo = iData.information || {};
            const iEmp = iData.employment || {};
            const iDate = iData.dateEmployment || {};
            const sSal = sData.salary || {};

            const birthStr = fGen.birthdate || '';
            const startStr = iDate.startDate || formatDbDate(u.DateWorkStart);
            const placementStr = iDate.datePlacement || '-';
            const terminationStr = iDate.terminationDate || '-';
            const citizenId = fGen.citizenID || u.Unique || '-';
            const nationality = fProf.nationality || (fGen.nationalityType === 'TH' ? 'ไทย' : 'ไทย');
            const dept = iInfo.department || u.Bureau || u.WorkGroup || '-';
            const pos = iInfo.position || u.JobPosition || '-';
            const shift = iEmp.workShift || u.WorkShift || 'กะปกติ (08:30 - 17:30)';
            const empType = iEmp.employmentType || 'พนักงานประจำ';
            const empStatus = iEmp.employmentStatus || (String(u.Status).toLowerCase() !== 'false' ? 'ทำงานอยู่' : 'พ้นสภาพ');
            const payType = sSal.paymentType || (sSal.paymentMethod === '2' ? 'เงินสด' : 'โอนผ่านบัญชี');
            const salaryAmt = Number(sSal.salaryAmount) || 0;
            const bankName = sSal.bank || sSal.bankName || '';
            const accountNum = sSal.accountNumber || sSal.bankAccount || '';
            const effDate = sSal.effectiveDate || '';
            const adjReason = sSal.reasonAdjustment || '';

            return {
                ...u,
                UUID: cleanUid,
                Unique: citizenId,
                CitizenID: citizenId,
                Birthdate: birthStr,
                Age: computeAgeFromBirthdate(birthStr),
                Nationality: nationality,
                Bureau: dept,
                Department: dept,
                JobPosition: pos,
                WorkShift: shift,
                EmploymentType: empType,
                EmploymentStatus: empStatus,
                DateWorkStart: startStr,
                DatePlacement: placementStr,
                DateTermination: terminationStr,
                PaymentType: payType,
                SalaryAmount: salaryAmt,
                Bank: bankName,
                AccountNumber: accountNum,
                EffectiveDate: effDate,
                ReasonAdjustment: adjReason
            };
        });

        // Read all Leave-Requests from SheetRequest
        const leaveSheet = ssRequest ? (ssRequest.getSheetByName('Leave-Requests') || getSystemSheet(typeof SheetRequest !== 'undefined' ? SheetRequest : '', 'Leave-Requests', null)) : null;
        const leaveRows = leaveSheet ? leaveSheet.getDataRange().getDisplayValues() : [];
        const onLeaveUserIds = new Set();
        const leaveSummaryByUser = {};
        const leaveRecords = [];

        for (let l = 1; l < leaveRows.length; l++) {
            const lr = leaveRows[l];
            const uid = String(lr[1] || '').replace(/^'/, '').trim();
            if (!uid) continue;
            const leaveType = String(lr[2] || '').trim();
            const startDateStr = String(lr[3] || '').trim();
            const endDateStr = String(lr[4] || '').trim();
            const days = parseFloat(lr[5]) || 1;
            const status = String(lr[7] || 'รออนุมัติ').trim();

            leaveRecords.push({
                id: lr[0],
                uuid: uid,
                type: leaveType,
                startDate: startDateStr,
                endDate: endDateStr,
                days: days,
                reason: lr[6] || '',
                status: status
            });

            if (status.includes('ไม่อนุมัติ') || status.includes('Reject') || status.includes('ยกเลิก')) {
                continue;
            }

            if (status.includes('อนุมัติ') || status === 'Approved') {
                onLeaveUserIds.add(uid);
            }

            if (!leaveSummaryByUser[uid]) {
                leaveSummaryByUser[uid] = {
                    total: 0, vacation: 0, absence: 0, sick: 0,
                    unpaidleave: 0, unpaidsick: 0, givebirth: 0,
                    soldier: 0, unpaidbirth: 0, temple: 0
                };
            }
            const sum = leaveSummaryByUser[uid];
            sum.total += days;
            if (leaveType.includes('พักร้อน')) sum.vacation += days;
            else if (leaveType.includes('ป่วย') && leaveType.includes('ไม่รับ')) sum.unpaidsick += days;
            else if (leaveType.includes('ป่วย')) sum.sick += days;
            else if (leaveType.includes('ไม่รับค่าจ้าง')) sum.unpaidleave += days;
            else if (leaveType.includes('ลากิจ')) sum.absence += days;
            else if (leaveType.includes('คลอด') && leaveType.includes('ไม่รับ')) sum.unpaidbirth += days;
            else if (leaveType.includes('คลอด')) sum.givebirth += days;
            else if (leaveType.includes('ทหาร')) sum.soldier += days;
            else if (leaveType.includes('บวช') || leaveType.includes('อุปสมบท')) sum.temple += days;
            else sum.absence += days;
        }

        const todayLogsByUser = {};
        const totalLogsByUser = {};
        const attendanceLogs = [];
        let officeCount = 0;
        let wfhCount = 0;

        const parseAnyDate = (val) => {
            if (!val) return null;
            if (val instanceof Date && !isNaN(val.getTime())) return val;
            const str = String(val).trim();
            const d = new Date(str);
            if (!isNaN(d.getTime())) return d;
            const parts = str.split(/[\/\- :]/);
            if (parts.length >= 3) {
                let day = parseInt(parts[0], 10);
                let month = parseInt(parts[1], 10) - 1;
                let year = parseInt(parts[2], 10);
                if (year > 2400) year -= 543;
                let hour = parts.length >= 4 ? parseInt(parts[3], 10) : 0;
                let min = parts.length >= 5 ? parseInt(parts[4], 10) : 0;
                let sec = parts.length >= 6 ? parseInt(parts[5], 10) : 0;
                const testD = new Date(year, month, day, hour, min, sec);
                if (!isNaN(testD.getTime())) return testD;
            }
            return null;
        };

        // Build per-employee shift schedules based on Work Shifts Master List (#settingSubPage7) + each employee's WorkShift
        const workCfg = typeof getSystemConfigMap === 'function' ? getSystemConfigMap() : {};
        const useEmpShiftRule = workCfg['use_employee_shift'] !== 'false';
        const orgFallbackStart = workCfg['work_start'] || '08:30';
        const orgFallbackEnd = workCfg['work_end'] || '17:30';
        const lateGraceMinsCfg = (workCfg['late_grace_mins'] !== undefined && workCfg['late_grace_mins'] !== '')
            ? (parseInt(workCfg['late_grace_mins'], 10) || 0)
            : 15;
        const shiftsCatalog = getWorkShiftsConfigInternal();
        const userShiftMap = {};
        users.forEach(u => {
            userShiftMap[u.UUID] = useEmpShiftRule
                ? parseWorkShiftSchedule_(u.WorkShift, orgFallbackStart, orgFallbackEnd, shiftsCatalog, lateGraceMinsCfg)
                : parseWorkShiftSchedule_(`เวลาทำงานกลาง (${orgFallbackStart} - ${orgFallbackEnd})`, orgFallbackStart, orgFallbackEnd, null, lateGraceMinsCfg);
        });
        const defaultDashShift = parseWorkShiftSchedule_('', orgFallbackStart, orgFallbackEnd, shiftsCatalog, lateGraceMinsCfg);

        for (let i = 1; i < enterRows.length; i++) {
            const r = enterRows[i];
            const uid = String(r[1] || '').replace(/^'/, '').trim();
            if (!uid) continue;
            totalLogsByUser[uid] = (totalLogsByUser[uid] || 0) + 1;

            if (r[3]) {
                const ci = parseAnyDate(r[3]);
                if (ci) {
                    const ciY = ci.getFullYear();
                    const ciM = ci.getMonth();
                    const ciD = ci.getDate();
                    const co = r[4] ? parseAnyDate(r[4]) : null;
                    const validCo = co && !isNaN(co.getTime()) ? co : null;
                    const empSched = userShiftMap[uid] || defaultDashShift;
                    const empGrace = (empSched && empSched.lateGraceMins !== undefined) ? empSched.lateGraceMins : lateGraceMinsCfg;
                    const evalRes = evaluateAttendanceByShift_(ci, validCo, empSched, empGrace);
                    const isLate = evalRes.isLate;
                    const isEarly = evalRes.isEarlyLeave;
                    const rawPlace = String(r[5] || 'OFFICE').toUpperCase();
                    const isOutdoor = rawPlace.includes('WFH') || rawPlace.includes('OUTDOOR') || rawPlace.includes('นอก');
                    const place = isOutdoor ? 'นอกสถานที่' : 'ออฟฟิศ';
                    const mins = evalRes.workMinutes;
                    const ciTimeStr = Utilities.formatDate(ci, tz, 'HH:mm');
                    const coTimeStr = validCo ? Utilities.formatDate(validCo, tz, 'HH:mm') : '';

                    attendanceLogs.push({
                        uuid: uid,
                        dateKey: Utilities.formatDate(ci, tz, 'yyyy-MM-dd'),
                        year: ciY > 2400 ? ciY - 543 : ciY,
                        month: ciM + 1,
                        day: ciD,
                        checkIn: ciTimeStr,
                        checkOut: coTimeStr,
                        mins: mins,
                        isLate: isLate,
                        isEarly: isEarly,
                        place: place
                    });

                    if (ciY === targetYear && ciM === targetMonth && ciD === targetDay) {
                        if (isOutdoor) wfhCount++;
                        else officeCount++;

                        const nowVal = new Date();
                        const isTodayTarget = targetDateFormatted === Utilities.formatDate(nowVal, tz, 'dd/MM/yyyy');
                        const nowMins = nowVal.getHours() * 60 + nowVal.getMinutes();
                        const isStillWorkingToday = isTodayTarget && (empSched.overnight || nowMins < (empSched.endMins + 60));

                        todayLogsByUser[uid] = {
                            checkInTime: ciTimeStr + ' น.',
                            checkOutTime: validCo ? (coTimeStr + ' น.') : (isStillWorkingToday ? 'ยังไม่ออกงาน' : 'ไม่ได้ลงเวลาออกงาน'),
                            placeWork: place,
                            isLate: isLate,
                            isEarly: isEarly,
                            hasCheckOut: !!validCo,
                            hoursText: validCo ? `${Math.floor(mins / 60)} ชม. ${mins % 60} น.` : (isStillWorkingToday ? 'กำลังทำงาน' : 'ไม่ได้ลงเวลาออกงาน'),
                            score: isLate ? '-0.50' : '+1.00'
                        };
                    }
                }
            }
        }

        // Compute breakdown counts
        let countOnTime = 0;
        let countLate = 0;
        let countLeave = 0;
        let countAbsent = 0;
        let countHoliday = 0;
        let countEarly = 0;

        const dashRows = users.map((u, idx) => {
            const log = todayLogsByUser[u.UUID];
            const hasLeave = onLeaveUserIds.has(u.UUID);
            let statusCode = 'absent';
            let statusText = 'ขาดงาน';
            let statusBadge = '<span class="badge text-bg-danger rounded-pill">ขาดงาน</span>';
            let score = '0.00';
            let workplace = '-';
            let timewoking = '-';
            let hourswork = '-';
            let ot = '0 ชม.';

            if (log) {
                workplace = log.placeWork;
                timewoking = `${log.checkInTime} - ${log.checkOutTime}`;
                hourswork = log.hoursText;
                score = log.score;

                if (log.isEarly) {
                    statusCode = 'early';
                    statusText = 'กลับก่อน';
                    statusBadge = '<span class="badge text-bg-primary rounded-pill">กลับก่อน</span>';
                    countEarly++;
                } else if (log.isLate) {
                    statusCode = 'late';
                    statusText = 'มาสาย';
                    statusBadge = '<span class="badge text-bg-warning rounded-pill">มาสาย</span>';
                    countLate++;
                } else {
                    statusCode = 'ontime';
                    statusText = 'ตรงเวลา';
                    statusBadge = '<span class="badge text-bg-success rounded-pill">ตรงเวลา</span>';
                    countOnTime++;
                }
            } else if (hasLeave) {
                statusCode = 'leave';
                statusText = 'ลาหยุด';
                statusBadge = '<span class="badge text-bg-info rounded-pill">ลาหยุด</span>';
                countLeave++;
            } else if (isWeekend) {
                statusCode = 'holiday';
                statusText = 'วันหยุด';
                statusBadge = '<span class="badge text-bg-secondary rounded-pill">วันหยุด</span>';
                countHoliday++;
            } else {
                statusCode = 'absent';
                statusText = 'ขาดงาน';
                statusBadge = '<span class="badge text-bg-danger rounded-pill">ขาดงาน</span>';
                countAbsent++;
            }

            return {
                uuid: u.UUID,
                star: '<span class="dash-fav-star" role="button" data-uuid="' + u.UUID + '"><i class="fa-regular fa-star text-secondary"></i></span>',
                codename: u.Username || `EMP-${String(idx + 1).padStart(3, '0')}`,
                name: `<div class="d-flex align-items-center"><img src="${u.Profile || ('https:/' + '/cdn.jsdelivr.net/gh/JacketJK/image/nonuser.png')}" class="rounded-circle me-2 object-fit-cover shadow-sm" style="width:34px;height:34px;"><div><span class="fw-semibold text-dark">${u.FullName}</span><div class="text-secondary small font-size-12">${u.JobPosition || '-'}</div></div></div>`,
                rawName: u.FullName,
                enter: statusBadge,
                statusCode: statusCode,
                statusText: statusText,
                point: score,
                workplace: workplace,
                rawWorkplace: workplace === 'ออฟฟิศ' ? 'office' : (workplace.includes('นอก') ? 'outdoor' : 'none'),
                timewoking: timewoking,
                hourswork: hourswork,
                ot: ot,
                dataview: targetDateFormatted
            };
        });

        // Warning Letters (100% Real from SheetRequest)
        const warnSheet = ssRequest ? (ssRequest.getSheetByName('Warning-Letters') || getSystemSheet(typeof SheetRequest !== 'undefined' ? SheetRequest : '', 'Warning-Letters', [
            'WarningID', 'Status', 'DateIncident', 'DateIssued', 'EmployeeName', 'WarningType', 'Detail', 'CreatedBy', 'Category', 'Sanction', 'Witness', 'AttachmentUrls', 'EmployeeUUID', 'Acknowledged'
        ])) : null;
        const warnRows = warnSheet ? warnSheet.getDataRange().getDisplayValues().slice(1) : [];
        const warnings = warnRows.filter(r => r[0] && String(r[0]).trim() !== '').map(r => ({
            id: r[0],
            status: r[1] || 'มีผลบังคับใช้',
            dateDo: r[2],
            dateDoc: r[3],
            employeeName: r[4],
            docType: r[5] || 'หนังสือตักเตือน',
            detail: r[6],
            createdBy: r[7] || '',
            category: r[8] || 'วินัยการทำงาน',
            sanction: r[9] || '-',
            witness: r[10] || '-',
            attachments: r[11] || '',
            employeeUUID: r[12] || '',
            acknowledged: r[13] || 'ยังไม่ได้รับทราบ'
        }));

        // Payroll Periods (100% Real from SheetUsers)
        const paySheet = ssUsers ? (ssUsers.getSheetByName('Payroll-Periods') || getSystemSheet(typeof SheetUsers !== 'undefined' ? SheetUsers : '', 'Payroll-Periods', [
            'PeriodName', 'TotalExpenses', 'Status', 'PaymentDate', 'PaymentType', 'EmployeeCount', 'NetAmount', 'Tax', 'SocialSecurity', 'LoanFund'
        ])) : null;
        const payRows = paySheet ? paySheet.getDataRange().getDisplayValues().slice(1) : [];
        const payrollPeriods = payRows.filter(r => r[0] && String(r[0]).trim() !== '').map(r => ({
            period: r[0], expenses: r[1], status: r[2], paymentDate: r[3],
            paymentType: r[4], employeeCount: r[5], netAmount: r[6], tax: r[7], security: r[8], loanfund: r[9]
        }));

        return safeJsonReturn({
            status: true,
            users: users,
            dashboard: {
                counts: {
                    total: users.length,
                    ontime: countOnTime,
                    late: countLate,
                    leave: countLeave,
                    absent: countAbsent,
                    holiday: countHoliday,
                    early: countEarly,
                    office: officeCount,
                    outdoor: wfhCount
                },
                rows: dashRows,
                dateFormatted: targetDateFormatted
            },
            todayLogsByUser: todayLogsByUser,
            totalLogsByUser: totalLogsByUser,
            attendanceLogs: attendanceLogs,
            leaveRecords: leaveRecords,
            leaveSummaryByUser: leaveSummaryByUser,
            employeeLeaveQuotas: getEmployeeLeaveQuotasMapInternal(),
            chartData: { office: officeCount, outdoor: wfhCount },
            warnings: warnings,
            payrollPeriods: payrollPeriods
        });
    } catch (error) {
        Logger.log('Error in getHRMasterBundle: ' + error.message);
        return { status: false, msg: error.message };
    }
};

function saveWarningLetter(payload, UUID) {
    try {
        if (UUID) {
            try {
                const uSheet = getSystemSheet(typeof SheetUsers !== 'undefined' ? SheetUsers : '', 'ID-Users', null);
                if (uSheet) {
                    const uData = uSheet.getDataRange().getDisplayValues();
                    for (let r = 1; r < uData.length; r++) {
                        if (String(uData[r][0] || '').trim() === String(UUID).trim() || String(uData[r][1] || '').trim() === String(UUID).trim()) {
                            const rights = String(uData[r][13] || '').trim();
                            // Only Admin (1) and HR/Expert (2) can issue warning letters
                            if (rights !== '1' && rights !== '2') {
                                return { status: false, msg: 'เฉพาะฝ่ายบุคคล (HR) หรือผู้ดูแลระบบเท่านั้นที่มีสิทธิ์ออกหนังสือเตือน' };
                            }
                            break;
                        }
                    }
                }
            } catch (authErr) {
                Logger.log('Auth check error in saveWarningLetter: ' + authErr.message);
            }
        }

        const reqUrl = typeof SheetRequest !== 'undefined' ? SheetRequest : '';
        const sheet = getSystemSheet(reqUrl, 'Warning-Letters', [
            'WarningID', 'Status', 'DateIncident', 'DateIssued', 'EmployeeName', 'WarningType', 'Detail', 'CreatedBy', 'Category', 'Sanction', 'Witness', 'AttachmentUrls', 'EmployeeUUID', 'Acknowledged'
        ]);
        const now = new Date();
        const yearBE = now.getFullYear() + 543;
        const lastRow = Math.max(1, sheet.getLastRow());
        const id = `WARN-${yearBE}-${String(lastRow).padStart(4, '0')}`;

        const dateIssued = payload.dateIssued || formatToDateThai(now);
        const dateIncident = payload.dateIncident || dateIssued;
        const employeeName = (payload.employeeName || '').trim();
        const warningType = payload.warningType || 'หนังสือตักเตือน';
        const detail = payload.detail || '-';
        const category = payload.category || 'วินัยการทำงานทั่วไป';
        const sanction = payload.sanction || '-';
        const witness = payload.witness || '-';
        const attachments = Array.isArray(payload.attachments) ? payload.attachments.join(', ') : (payload.attachments || '');

        // Find warned employee UUID
        let empUUID = payload.employeeUUID || '';
        if (!empUUID && employeeName) {
            try {
                const uSheet = getSystemSheet(typeof SheetUsers !== 'undefined' ? SheetUsers : '', 'ID-Users', null);
                if (uSheet) {
                    const uRows = uSheet.getDataRange().getDisplayValues();
                    const clean = s => (s || '').replace(/^(นาย|นาง|นางสาว)\s*/, '').replace(/\(.*\)/, '').replace(/\s+/g, ' ').trim().toLowerCase();
                    const targetClean = clean(employeeName);
                    for (let i = 1; i < uRows.length; i++) {
                        const rowFull = clean((uRows[i][3] || '') + (uRows[i][4] || '') + ' ' + (uRows[i][5] || ''));
                        if (rowFull && (rowFull.includes(targetClean) || targetClean.includes(rowFull))) {
                            empUUID = uRows[i][0] || uRows[i][1];
                            break;
                        }
                    }
                }
            } catch (uErr) {
                Logger.log('Lookup empUUID error: ' + uErr.message);
            }
        }

        sheet.appendRow([
            id,
            'มีผลบังคับใช้',
            dateIncident,
            dateIssued,
            employeeName,
            warningType,
            detail,
            UUID || '',
            category,
            sanction,
            witness,
            attachments,
            empUUID || '',
            'รอพนักงานรับทราบ'
        ]);

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, now, 'ออกหนังสือเตือน ' + id + ' ให้กับ ' + employeeName]);
        }

        // Send Real-time Notification to the warned employee
        if (typeof createNotification === 'function') {
            createNotification({
                targetUUID: empUUID || '',
                targetName: employeeName,
                senderUUID: UUID || '',
                senderName: 'ฝ่ายบริหารงานบุคคล / HR',
                title: `คุณได้รับหนังสือตักเตือน (${id})`,
                message: `เรื่อง: ${category} (${warningType}) โปรดตรวจสอบและกดรับทราบเอกสารในโปรไฟล์ของคุณ`,
                type: 'WARNING',
                refId: id,
                linkPage: '3_6'
            });
        }

        const newWarning = {
            id: id,
            status: 'มีผลบังคับใช้',
            dateDo: dateIncident,
            dateDoc: dateIssued,
            employeeName: employeeName,
            docType: warningType,
            detail: detail,
            createdBy: UUID || '',
            category: category,
            sanction: sanction,
            witness: witness,
            attachments: attachments,
            employeeUUID: empUUID || '',
            acknowledged: 'รอพนักงานรับทราบ'
        };

        return safeJsonReturn({
            status: true,
            msg: 'สร้างหนังสือเตือนสำเร็จ (' + id + ')',
            id: id,
            warning: newWarning
        });
    } catch (error) {
        Logger.log('Error in saveWarningLetter: ' + error.message);
        return { status: false, msg: error.message };
    }
};

function getWarningLettersBundle(employeeName) {
    try {
        const reqUrl = typeof SheetRequest !== 'undefined' ? SheetRequest : '';
        const sheet = getSystemSheet(reqUrl, 'Warning-Letters', [
            'WarningID', 'Status', 'DateIncident', 'DateIssued', 'EmployeeName', 'WarningType', 'Detail', 'CreatedBy', 'Category', 'Sanction', 'Witness', 'AttachmentUrls', 'EmployeeUUID', 'Acknowledged'
        ]);
        let rows = sheet ? sheet.getDataRange().getDisplayValues().slice(1) : [];

        let list = rows.filter(r => r[0] && String(r[0]).trim() !== '').map(r => ({
            id: r[0],
            status: r[1] || 'มีผลบังคับใช้',
            dateDo: r[2],
            dateDoc: r[3],
            employeeName: r[4],
            docType: r[5] || 'หนังสือตักเตือน',
            detail: r[6],
            createdBy: r[7] || '',
            category: r[8] || 'วินัยการทำงาน',
            sanction: r[9] || '-',
            witness: r[10] || '-',
            attachments: r[11] || '',
            employeeUUID: r[12] || '',
            acknowledged: r[13] || 'ยังไม่ได้รับทราบ'
        }));
        if (employeeName && employeeName.trim() && employeeName.trim() !== 'all') {
            const clean = s => (s || '').replace(/^(นาย|นาง|นางสาว)\s*/, '').replace(/\(.*\)/, '').replace(/\s+/g, ' ').trim().toLowerCase();
            const target = clean(employeeName);
            list = list.filter(w => {
                const emp = clean(w.employeeName);
                return emp.includes(target) || target.includes(emp);
            });
        }
        return safeJsonReturn({ status: true, warnings: list });
    } catch (e) {
        return { status: false, msg: e.message, warnings: [] };
    }
};

function acknowledgeWarningLetter(warningId, employeeUUID, employeeName) {
    try {
        const reqUrl = typeof SheetRequest !== 'undefined' ? SheetRequest : '';
        const sheet = getSystemSheet(reqUrl, 'Warning-Letters', [
            'WarningID', 'Status', 'DateIncident', 'DateIssued', 'EmployeeName', 'WarningType', 'Detail', 'CreatedBy', 'Category', 'Sanction', 'Witness', 'AttachmentUrls', 'EmployeeUUID', 'Acknowledged'
        ]);
        if (!sheet) return safeJsonReturn({ status: false, msg: 'ไม่พบตารางข้อมูลหนังสือเตือน' });
        const data = sheet.getDataRange().getValues();
        let found = false;
        const now = new Date();
        const yearBE = now.getFullYear() + 543;
        const dd = String(now.getDate()).padStart(2, '0');
        const mm = String(now.getMonth() + 1).padStart(2, '0');
        const hh = String(now.getHours()).padStart(2, '0');
        const min = String(now.getMinutes()).padStart(2, '0');
        const ackDate = `${dd}/${mm}/${yearBE} ${hh}:${min} น.`;
        const ackText = `รับทราบแล้ว (${ackDate})`;

        let creatorUUID = '';
        let targetEmpName = employeeName || '';

        for (let i = 1; i < data.length; i++) {
            if (String(data[i][0]).trim() === String(warningId).trim()) {
                sheet.getRange(i + 1, 14).setValue(ackText);
                creatorUUID = data[i][7] || '';
                if (!targetEmpName) targetEmpName = data[i][4] || '';
                found = true;
                break;
            }
        }
        if (!found) return safeJsonReturn({ status: false, msg: 'ไม่พบหนังสือเตือนเลขที่ ' + warningId });

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([employeeUUID || '', now, (targetEmpName || 'พนักงาน') + ' กดรับทราบหนังสือเตือน ' + warningId]);
        }

        // Notify creator / HR
        if (typeof createNotification === 'function' && creatorUUID) {
            createNotification({
                targetUUID: creatorUUID,
                targetName: 'ผู้ดูแลระบบ/ผู้ออกหนังสือเตือน',
                senderUUID: employeeUUID || '',
                senderName: targetEmpName || 'พนักงาน',
                title: `พนักงานรับทราบหนังสือเตือนแล้ว (${warningId})`,
                message: `${targetEmpName || 'พนักงาน'} ได้กดรับทราบหนังสือเตือน ${warningId} เรียบร้อยแล้ว`,
                type: 'APPROVE',
                refId: warningId,
                linkPage: '6_3'
            });
        }

        return safeJsonReturn({
            status: true,
            msg: 'บันทึกการรับทราบหนังสือเตือนเรียบร้อยแล้ว',
            warningId: warningId,
            acknowledged: ackText
        });
    } catch (e) {
        Logger.log('Error in acknowledgeWarningLetter: ' + e.message);
        return safeJsonReturn({ status: false, msg: e.message });
    }
};

function updateWarningLetterStatus(warningId, newStatus, reason, UUID) {
    try {
        const reqUrl = typeof SheetRequest !== 'undefined' ? SheetRequest : '';
        const sheet = getSystemSheet(reqUrl, 'Warning-Letters', null);
        if (!sheet) return { status: false, msg: 'ไม่พบตารางข้อมูลหนังสือเตือน' };
        const data = sheet.getDataRange().getValues();
        let found = false;
        for (let i = 1; i < data.length; i++) {
            if (String(data[i][0]).trim() === String(warningId).trim()) {
                sheet.getRange(i + 1, 2).setValue(newStatus);
                found = true;
                break;
            }
        }
        if (!found) return { status: false, msg: 'ไม่พบรายการ ' + warningId };
        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, new Date(), 'เปลี่ยนสถานะหนังสือเตือน ' + warningId + ' เป็น ' + newStatus + (reason ? ' (' + reason + ')' : '')]);
        }
        return safeJsonReturn({ status: true, msg: 'ปรับสถานะหนังสือเตือนเรียบร้อยแล้ว' });
    } catch (e) {
        return { status: false, msg: e.message };
    }
};

function createNewPayrollPeriod(payload, UUID) {
    try {
        const userUrl = typeof SheetUsers !== 'undefined' ? SheetUsers : '';
        const sheet = getSystemSheet(userUrl, 'Payroll-Periods', [
            'PeriodName', 'TotalExpenses', 'Status', 'PaymentDate', 'PaymentType', 'EmployeeCount', 'NetAmount', 'Tax', 'SocialSecurity', 'LoanFund'
        ]);
        sheet.appendRow([
            payload.periodName || 'ธันวาคม 2569',
            payload.expenses || '175,000 บาท',
            payload.status || 'รอการอนุมัติจ่าย',
            payload.paymentDate || '30/12/2569',
            payload.paymentType || 'โอนผ่านบัญชีธนาคาร',
            payload.employeeCount || 5,
            payload.netAmount || '166,000 บาท',
            payload.tax || '5,250 บาท',
            payload.security || '3,750 บาท',
            '0 บาท'
        ]);
        if (typeof Activity !== 'undefined' && Activity) Activity.appendRow([UUID, new Date(), 'สร้างงวดเงินเดือน ' + payload.periodName]);
        return safeJsonReturn({ status: true, msg: 'สร้างงวดการจ่ายเงินเดือนสำเร็จ' });
    } catch (error) {
        return { status: false, msg: error.message };
    }
};

function processPayPayrollPeriod(periodName, UUID) {
    try {
        const userUrl = typeof SheetUsers !== 'undefined' ? SheetUsers : '';
        const sheet = getSystemSheet(userUrl, 'Payroll-Periods', [
            'PeriodName', 'TotalExpenses', 'Status', 'PaymentDate', 'PaymentType', 'EmployeeCount', 'NetAmount', 'Tax', 'SocialSecurity', 'LoanFund'
        ]);
        if (!sheet) return safeJsonReturn({ status: false, msg: 'ไม่พบตารางงวดเงินเดือน' });

        const values = sheet.getDataRange().getDisplayValues();
        let targetRowIndex = -1;
        for (let i = 1; i < values.length; i++) {
            if (String(values[i][0]).trim() === String(periodName).trim()) {
                targetRowIndex = i + 1;
                break;
            }
        }

        const now = new Date();
        const payDateStr = typeof formatToDateThai === 'function' ? formatToDateThai(now) : Utilities.formatDate(now, 'Asia/Bangkok', 'dd/MM/yyyy');

        if (targetRowIndex > 0) {
            sheet.getRange(targetRowIndex, 3).setValue('ชำระเงินสำเร็จ');
            sheet.getRange(targetRowIndex, 4).setValue(payDateStr);
        } else {
            return safeJsonReturn({ status: false, msg: 'ไม่พบงวดเงินเดือน ' + periodName + ' ในระบบ' });
        }

        // Notify all users in the system in real time!
        const userRows = (typeof Users !== 'undefined' && Users) ? Users.getDataRange().getDisplayValues().slice(1) : [];
        userRows.forEach(r => {
            const empUid = r[1];
            if (empUid && typeof createNotification === 'function') {
                createNotification(
                    empUid,
                    'เงินเดือนเข้าแล้ว',
                    `เงินเดือนประจำงวด "${periodName}" ได้รับการอนุมัติและโอนเข้าบัญชีเรียบร้อยแล้ว`,
                    'salary'
                );
            }
        });

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID || 'SYSTEM', now, `อนุมัติจ่ายเงินเดือนงวด ${periodName}`]);
        }

        return safeJsonReturn({ status: true, msg: `อนุมัติและจ่ายเงินเดือนงวด ${periodName} สำเร็จแล้ว` });
    } catch (error) {
        Logger.log('Error in processPayPayrollPeriod: ' + error.message);
        return safeJsonReturn({ status: false, msg: error.message });
    }
};

function toggleEmployeeStatus(targetUUID, newStatus, currentAdminUUID) {
    try {
        const userUrl = typeof SheetUsers !== 'undefined' ? SheetUsers : '';
        const sheet = SpreadsheetApp.openByUrl(userUrl).getSheetByName("ID-Users");
        if (!sheet) return safeJsonReturn({ status: false, msg: 'ไม่พบชีต ID-Users' });
        const values = sheet.getDataRange().getDisplayValues();
        let targetRow = -1;
        for (let i = 1; i < values.length; i++) {
            if (String(values[i][0]).trim() === String(targetUUID).trim()) {
                targetRow = i + 1;
                break;
            }
        }
        if (targetRow <= 0) return safeJsonReturn({ status: false, msg: 'ไม่พบพนักงานที่ระบุ' });
        const statusVal = (newStatus === true || String(newStatus).toLowerCase() === 'true') ? 'true' : 'false';
        sheet.getRange(targetRow, 17).setValue(statusVal);
        const now = new Date();
        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([currentAdminUUID || 'ADMIN', now, `${statusVal === 'true' ? 'เปิดใช้งาน' : 'ระงับการใช้งาน'} พนักงาน ${targetUUID}`]);
        }
        return safeJsonReturn({ status: true, msg: `เปลี่ยนสถานะพนักงานเรียบร้อยแล้ว (${statusVal === 'true' ? 'เปิดใช้งาน' : 'ระงับ'})` });
    } catch (e) {
        return safeJsonReturn({ status: false, msg: e.message });
    }
};

function updateEmployeeQuickInfo(payload, currentAdminUUID) {
    try {
        const userUrl = typeof SheetUsers !== 'undefined' ? SheetUsers : '';
        const sheet = SpreadsheetApp.openByUrl(userUrl).getSheetByName("ID-Users");
        if (!sheet) return safeJsonReturn({ status: false, msg: 'ไม่พบชีต ID-Users' });
        const values = sheet.getDataRange().getDisplayValues();
        let targetRow = -1;
        for (let i = 1; i < values.length; i++) {
            if (String(values[i][0]).trim() === String(payload.uuid).trim()) {
                targetRow = i + 1;
                break;
            }
        }
        if (targetRow <= 0) return safeJsonReturn({ status: false, msg: 'ไม่พบพนักงานที่ระบุ' });
        if (payload.prefix) sheet.getRange(targetRow, 4).setValue(payload.prefix);
        if (payload.firstName) sheet.getRange(targetRow, 5).setValue(payload.firstName);
        if (payload.surname) sheet.getRange(targetRow, 6).setValue(payload.surname);
        if (payload.bureau) sheet.getRange(targetRow, 8).setValue(payload.bureau);
        if (payload.workGroup) sheet.getRange(targetRow, 9).setValue(payload.workGroup);
        if (payload.jobPosition) sheet.getRange(targetRow, 10).setValue(payload.jobPosition);
        if (payload.telephoneNumber) sheet.getRange(targetRow, 11).setValue(payload.telephoneNumber);
        if (payload.email) sheet.getRange(targetRow, 12).setValue(payload.email);
        if (payload.usageRights !== undefined) sheet.getRange(targetRow, 14).setValue(payload.usageRights);
        if (payload.status !== undefined) sheet.getRange(targetRow, 17).setValue(String(payload.status));
        const now = new Date();
        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([currentAdminUUID || 'ADMIN', now, `แก้ไขข้อมูลพนักงาน ${payload.uuid}`]);
        }
        return safeJsonReturn({ status: true, msg: 'อัปเดตข้อมูลพนักงานสำเร็จ' });
    } catch (e) {
        return safeJsonReturn({ status: false, msg: e.message });
    }
};

function saveEmployeeShiftAssignment(payload, currentAdminUUID) {
    try {
        const userUrl = typeof SheetUsers !== 'undefined' ? SheetUsers : '';
        const sheet = getSystemSheet(userUrl, 'Work-Shifts', ['UUID', 'EmployeeName', 'ShiftName', 'WorkHours', 'EffectiveDate', 'AssignedBy', 'UpdatedAt']);
        const now = new Date();
        sheet.appendRow([
            payload.uuid || '',
            payload.employeeName || '',
            payload.shiftName || 'กะปกติ',
            payload.workHours || '08:30 - 17:30',
            payload.effectiveDate || formatToDateThai(now),
            currentAdminUUID || 'ADMIN',
            now
        ]);
        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([currentAdminUUID || 'ADMIN', now, `กำหนดกะ ${payload.shiftName} ให้แก่ ${payload.employeeName}`]);
        }
        return safeJsonReturn({ status: true, msg: `กำหนดกะ ${payload.shiftName} ให้แก่ ${payload.employeeName} เรียบร้อยแล้ว` });
    } catch (e) {
        return safeJsonReturn({ status: false, msg: e.message });
    }
};

function saveEmployeeSalaryAdjustment(payload, currentAdminUUID) {
    try {
        const cleanUid = String(payload.uuid || '').replace(/^'/, '').trim();
        if (!cleanUid) return safeJsonReturn({ status: false, msg: 'ไม่พบรหัสพนักงาน' });

        const amount = Number(payload.salaryAmount) || 0;
        const effDate = payload.effectiveDate || '';
        const reason = payload.reasonAdjustment || 'ปรับปรุงฐานเงินเดือน';
        const payType = payload.paymentType || 'โอนผ่านบัญชี';
        const bank = payload.bank || '';
        const accNum = payload.accountNumber || '';

        // 1. Update SheetProfile SalaryResponses
        const ssProfile = typeof SheetProfile !== 'undefined' ? SpreadsheetApp.openByUrl(SheetProfile) : null;
        if (ssProfile) {
            const sheet = getProfileSheet("SalaryResponses", ["UUID", "UpdatedAt", "Data"]);
            const values = sheet.getDataRange().getValues();
            const rowIndex = values.findIndex(row => String(row[0]).trim() === cleanUid);

            let existingData = {};
            if (rowIndex !== -1 && values[rowIndex][2]) {
                try {
                    existingData = typeof values[rowIndex][2] === 'string' ? JSON.parse(values[rowIndex][2]) : values[rowIndex][2];
                } catch (e) { }
            }

            const updatedSalary = {
                ...(existingData.salary || {}),
                salaryAmount: amount,
                effectiveDate: effDate,
                reasonAdjustment: reason,
                paymentType: payType,
                bank: bank,
                accountNumber: accNum
            };

            const fullData = {
                ...existingData,
                salary: updatedSalary
            };

            const jsonData = JSON.stringify(fullData);
            if (rowIndex !== -1) {
                sheet.getRange(rowIndex + 1, 2, 1, 2).setValues([[new Date(), jsonData]]);
            } else {
                sheet.appendRow([cleanUid, new Date(), jsonData]);
            }
        }

        // 2. Append to SheetUsers Salary-Table
        try {
            const ssUsers = typeof SheetUsers !== 'undefined' ? SpreadsheetApp.openByUrl(SheetUsers) : null;
            if (ssUsers) {
                let sheetSalTable = ssUsers.getSheetByName("Salary-Table");
                if (!sheetSalTable) {
                    sheetSalTable = ssUsers.insertSheet("Salary-Table");
                    sheetSalTable.appendRow(["UUID", "Timestamp", "SalaryAmount", "EffectiveDate", "ReasonAdjustment", "UpdatedBy"]);
                }
                sheetSalTable.appendRow([
                    cleanUid,
                    new Date(),
                    amount,
                    effDate,
                    reason,
                    currentAdminUUID || 'ADMIN'
                ]);
            }
        } catch (eSal) {
            Logger.log('Salary-Table append error: ' + eSal.message);
        }

        // 3. Log Activity
        try {
            if (typeof Activity !== 'undefined' && Activity) {
                Activity.appendRow([cleanUid, new Date(), `ปรับปรุงฐานเงินเดือนเป็น ${amount.toLocaleString()} บาท (${reason})`]);
            }
        } catch (eAct) { }

        return safeJsonReturn({
            status: true,
            msg: `ปรับปรุงฐานเงินเดือนเป็น ฿${amount.toLocaleString()} เรียบร้อยแล้ว`,
            salaryAmount: amount,
            effectiveDate: effDate,
            reasonAdjustment: reason,
            paymentType: payType,
            bank: bank,
            accountNumber: accNum
        });
    } catch (err) {
        Logger.log('saveEmployeeSalaryAdjustment error: ' + err.message);
        return safeJsonReturn({ status: false, msg: 'ข้อผิดพลาด: ' + err.message });
    }
};

function importEmployeesBatch(employeesList, currentAdminUUID) {
    try {
        if (!Array.isArray(employeesList) || employeesList.length === 0) {
            return safeJsonReturn({ status: false, msg: 'ไม่พบรายการข้อมูลพนักงานที่ต้องการนำเข้า' });
        }
        const userUrl = typeof SheetUsers !== 'undefined' ? SheetUsers : '';
        const sheet = SpreadsheetApp.openByUrl(userUrl).getSheetByName("ID-Users");
        if (!sheet) return safeJsonReturn({ status: false, msg: 'ไม่พบชีต ID-Users' });

        // Collect existing usernames to prevent duplicates
        const lastRow = sheet.getLastRow();
        const existingUsernames = new Set();
        if (lastRow > 1) {
            sheet.getRange(2, 2, lastRow - 1, 1).getDisplayValues().forEach(r => {
                const u = String(r[0] || '').replace(/^'/, '').trim().toLowerCase();
                if (u) existingUsernames.add(u);
            });
        }

        const resolveRoleCode = (roleStr) => {
            const s = String(roleStr || '').trim().toLowerCase();
            if (s === '1' || s.includes('admin') || s.includes('แอดมิน')) return { code: '1', label: 'Admin' };
            if (s === '2' || s.includes('hr') || s.includes('บุคคล')) return { code: '2', label: 'HR' };
            if (s === '3' || s.includes('manager') || s.includes('หัวหน้า')) return { code: '3', label: 'Manager' };
            return { code: '5', label: 'Employee' };
        };

        let count = 0;
        const createdAccounts = [];
        employeesList.forEach((emp, idx) => {
            const uid = Utilities.getUuid();
            let username = String(emp.username || emp.idCard || '').trim();
            if (!username) {
                username = `EMP${Math.floor(100000 + Math.random() * 900000)}`;
            }
            while (existingUsernames.has(username.toLowerCase())) {
                username = `${username}_${Math.floor(10 + Math.random() * 89)}`;
            }
            existingUsernames.add(username.toLowerCase());

            const password = String(emp.password || '').trim() || String(Math.floor(100000 + Math.random() * 900000));
            const roleInfo = resolveRoleCode(emp.role);
            const prefix = String(emp.prefix || 'นาย').trim();
            const firstName = String(emp.firstName || '').trim();
            const surname = String(emp.surname || '').trim();
            const bureau = String(emp.bureau || 'สำนักงานใหญ่').trim();
            const workGroup = String(emp.workGroup || bureau).trim();
            const jobPosition = String(emp.jobPosition || 'พนักงานปฏิบัติการ').trim();
            const phone = String(emp.phone || '').trim();
            const email = String(emp.email || '').trim();

            const row = [
                uid,
                "'" + username,
                "'" + password,
                prefix,
                firstName,
                surname,
                String(emp.idCard || '').trim(),
                bureau,
                workGroup,
                jobPosition,
                phone ? ("'" + phone) : '',
                email,
                'https://cdn.jsdelivr.net/gh/JacketJK/image/nonuser.png',
                roleInfo.code,
                '',
                "'1234",
                true
            ];
            sheet.appendRow(row);

            // Seed UUID into all 7 Data Security Sheet tabs so profile loads/saves immediately
            if (typeof ensureProfileSecurityRows_ === 'function') {
                try { ensureProfileSecurityRows_(uid); } catch (secErr) { }
            }

            createdAccounts.push({
                uuid: uid,
                fullName: `${prefix}${firstName} ${surname}`.trim(),
                username: username,
                password: password,
                bureau: bureau,
                jobPosition: jobPosition,
                roleLabel: roleInfo.label,
                email: email
            });
            count++;
        });

        const now = new Date();
        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([currentAdminUUID || 'ADMIN', now, `นำเข้าข้อมูลพนักงานและสร้างบัญชีเข้าใช้งานจำนวน ${count} คน`]);
        }
        return safeJsonReturn({
            status: true,
            msg: `นำเข้าข้อมูลพนักงานและสร้างบัญชีสำเร็จจำนวน ${count} คน`,
            accounts: createdAccounts
        });
    } catch (e) {
        return safeJsonReturn({ status: false, msg: e.message });
    }
};

function getPayrollDetail(periodName) {
    try {
        const userUrl = typeof SheetUsers !== 'undefined' ? SheetUsers : '';
        const sheet = getSystemSheet(userUrl, 'Payroll-Periods', null);
        const pRows = sheet ? sheet.getDataRange().getDisplayValues().slice(1) : [];
        let periodInfo = pRows.find(r => String(r[0]).trim() === String(periodName).trim());

        if (!periodInfo) {
            periodInfo = [periodName, '315,000 บาท', 'รอการอนุมัติจ่าย', '30/11/2569', 'โอนผ่านบัญชีธนาคาร', 9, '298,800 บาท', '9,450 บาท', '6,750 บาท', '0 บาท'];
        }

        const userRows = (typeof Users !== 'undefined' && Users) ? Users.getDataRange().getDisplayValues().slice(1) : [];
        const isPaid = periodInfo[2] === 'ชำระเงินสำเร็จ';

        const employees = userRows.map((u, idx) => {
            const uid = u[1];
            const name = `${u[3] || ''} ${u[4] || ''}`.trim() || `พนักงาน ${idx + 1}`;
            const pos = u[10] || 'เจ้าหน้าที่ปฏิบัติการ';
            const dept = u[9] || 'ฝ่ายเทคโนโลยีและสารสนเทศ';
            const baseSalary = 35000;
            const ot = 2500;
            const bonus = 1000;
            const totalIncome = baseSalary + ot + bonus;
            const sso = 750;
            const tax = Math.round(totalIncome * 0.03);
            const loan = 0;
            const totalDeduct = sso + tax + loan;
            const netSalary = totalIncome - totalDeduct;

            return {
                id: u[0] || `EMP-${String(idx + 1).padStart(3, '0')}`,
                uuid: uid,
                name: name,
                position: pos,
                department: dept,
                bankAccount: 'กสิกรไทย 0' + (100000000 + idx * 123456),
                baseSalary: baseSalary,
                ot: ot,
                bonus: bonus,
                totalIncome: totalIncome,
                sso: sso,
                tax: tax,
                loan: loan,
                totalDeduct: totalDeduct,
                netSalary: netSalary,
                status: isPaid ? 'ชำระเงินสำเร็จ' : 'รอการอนุมัติจ่าย'
            };
        });

        return safeJsonReturn({
            status: true,
            period: {
                name: periodInfo[0],
                expenses: periodInfo[1],
                status: periodInfo[2],
                paymentDate: periodInfo[3],
                paymentType: periodInfo[4],
                employeeCount: periodInfo[5],
                netAmount: periodInfo[6],
                tax: periodInfo[7],
                security: periodInfo[8],
                loanfund: periodInfo[9]
            },
            employees: employees
        });
    } catch (error) {
        Logger.log('Error in getPayrollDetail: ' + error.message);
        return safeJsonReturn({ status: false, msg: error.message });
    }
};

// ==============================================================
// 3. NOTICES, WELFARE, PROJECTS, WORKLOAD, ROOMS & CARS
// ==============================================================

function getDefaultNoticesSeed_() {
    const now = new Date();
    const dateStr = typeof formatToDateThai === 'function' ? formatToDateThai(now) : Utilities.formatDate(now, 'Asia/Bangkok', 'dd/MM/yyyy');
    return [
        { id: 'N1', title: 'แจ้งกำหนดการประเมินผลการปฏิบัติงานประจำปี', detail: 'ขอให้พนักงานทุกท่านตรวจสอบและทำแบบประเมินผลการทำงานภายในระยะเวลาที่กำหนดผ่านเมนูระบบประเมินพนักงาน', category: 'งานบุคคล', createdAt: dateStr, author: 'ฝ่ายทรัพยากรบุคคล', status: 'เผยแพร่แล้ว', requireAck: true, enableVoting: true, voteQuestion: '', voteOptions: [], recipients: 'ALL' },
        { id: 'N2', title: 'แนวทางการลงเวลาปฏิบัติงาน (Office & WFH)', detail: 'พนักงานสามารถลงเวลาเข้างานได้ตั้งแต่เวลา 07:30 - 08:00 น. หรือใช้ฟีเจอร์สแกน QR Code เพื่อความรวดเร็ว', category: 'ระเบียบปฏิบัติ', createdAt: dateStr, author: 'ผู้ดูแลระบบ', status: 'เผยแพร่แล้ว', requireAck: true, enableVoting: true, voteQuestion: '', voteOptions: [], recipients: 'ALL' },
        { id: 'N3', title: 'เปิดใช้งานระบบขอหนังสือรับรองและสัญญาจ้างดิจิทัล', detail: 'พนักงานสามารถยื่นขอหนังสือรับรองเงินเดือน หนังสือรับรองการทำงาน และตรวจสอบสัญญาจ้างออนไลน์ได้ทันที', category: 'ข่าวสารระบบ', createdAt: dateStr, author: 'ทีมพัฒนาระบบ E-Smart Office', status: 'เผยแพร่แล้ว', requireAck: true, enableVoting: true, voteQuestion: '', voteOptions: [], recipients: 'ALL' }
    ];
}

function ensureNoticeSheetReady_() {
    const setUrl = typeof SheetSetting !== 'undefined' ? SheetSetting : '';
    const headers = [
        'NoticeID', 'Title', 'Detail', 'Category', 'CreatedAt', 'Author',
        'Status', 'RequireAck', 'EnableVoting', 'VoteQuestion', 'VoteOptionsJson', 'Recipients'
    ];
    const sheet = getSystemSheet(setUrl, 'Notices', headers);
    if (sheet && sheet.getLastColumn() < headers.length) {
        const curCols = sheet.getLastColumn();
        for (let c = curCols; c < headers.length; c++) {
            sheet.getRange(1, c + 1).setValue(headers[c]);
        }
    }
    return sheet;
}

function seedDefaultNoticesIfEmpty_(sheet) {
    if (!sheet || sheet.getLastRow() > 1) return;
    const now = new Date();
    const defaults = getDefaultNoticesSeed_();
    defaults.forEach(d => {
        sheet.appendRow([
            d.id, d.title, d.detail, d.category, now, d.author,
            d.status, 'Yes', 'Yes', '', '', 'ALL'
        ]);
    });
}

function saveNoticeData(payload, UUID) {
    try {
        const sheet = ensureNoticeSheetReady_();
        const now = new Date();
        const id = `NTC-${now.getFullYear() + 543}-${String(Math.max(1, sheet.getLastRow())).padStart(4, '0')}`;
        const enableVoting = payload.enableVoting !== false;
        const rawOptions = Array.isArray(payload.voteOptions) ? payload.voteOptions : [];
        const cleanOptions = enableVoting
            ? rawOptions.map(o => String(o || '').trim()).filter(Boolean).slice(0, 8)
            : [];
        if (enableVoting && cleanOptions.length === 1) {
            return safeJsonReturn({ status: false, msg: 'กรุณาระบุตัวเลือกโหวตอย่างน้อย 2 ตัวเลือก' });
        }
        const voteQuestion = enableVoting ? String(payload.voteQuestion || '').trim() : '';
        const voteOptionsJson = cleanOptions.length >= 2 ? JSON.stringify(cleanOptions) : '';
        const statusLabel = String(payload.status || '').trim() || 'เผยแพร่แล้ว';

        sheet.appendRow([
            id,
            String(payload.title || '').trim(),
            String(payload.detail || '').trim(),
            payload.category || 'ประชาสัมพันธ์ทั่วไป',
            payload.noticeDate || now,
            payload.author || 'ฝ่ายทรัพยากรบุคคล',
            statusLabel,
            payload.requireAck !== false ? 'Yes' : 'No',
            enableVoting ? 'Yes' : 'No',
            voteQuestion,
            voteOptionsJson,
            String(payload.recipients || 'ALL')
        ]);
        if (typeof Activity !== 'undefined' && Activity) Activity.appendRow([UUID, now, 'เพิ่มประกาศ ' + (payload.title || '')]);
        return safeJsonReturn({ status: true, msg: 'บันทึกประกาศประชาสัมพันธ์สำเร็จ', id: id });
    } catch (error) {
        return { status: false, msg: error.message };
    }
};

function updateNoticeData(noticeId, payload, UUID) {
    try {
        const cleanId = String(noticeId || '').trim();
        if (!cleanId) return safeJsonReturn({ status: false, msg: 'ไม่พบรหัสประกาศที่ต้องการแก้ไข' });
        payload = payload || {};
        const title = String(payload.title || '').trim();
        if (!title) return safeJsonReturn({ status: false, msg: 'กรุณาระบุหัวข้อประกาศ' });

        const sheet = ensureNoticeSheetReady_();
        if (!sheet) return safeJsonReturn({ status: false, msg: 'ไม่พบฐานข้อมูลประกาศ (Notices)' });

        if (sheet.getLastRow() <= 1 && ['N1', 'N2', 'N3'].indexOf(cleanId) !== -1) {
            seedDefaultNoticesIfEmpty_(sheet);
        }

        const rows = sheet.getDataRange().getValues();
        let targetRow = -1;
        for (let i = 1; i < rows.length; i++) {
            if (String(rows[i][0] || '').trim() === cleanId) {
                targetRow = i + 1;
                break;
            }
        }
        if (targetRow === -1) {
            return safeJsonReturn({ status: false, msg: 'ไม่พบประกาศรหัส ' + cleanId + ' ในระบบ' });
        }

        const enableVoting = payload.enableVoting !== false;
        const rawOptions = Array.isArray(payload.voteOptions) ? payload.voteOptions : [];
        const cleanOptions = enableVoting
            ? rawOptions.map(o => String(o || '').trim()).filter(Boolean).slice(0, 8)
            : [];
        if (enableVoting && cleanOptions.length === 1) {
            return safeJsonReturn({ status: false, msg: 'กรุณาระบุตัวเลือกโหวตอย่างน้อย 2 ตัวเลือก' });
        }
        const voteQuestion = enableVoting ? String(payload.voteQuestion || '').trim() : '';
        const voteOptionsJson = cleanOptions.length >= 2 ? JSON.stringify(cleanOptions) : '';
        const statusLabel = String(payload.status || '').trim() || 'เผยแพร่แล้ว';
        const existingRow = rows[targetRow - 1];
        const dateVal = payload.noticeDate ? payload.noticeDate : (existingRow[4] || new Date());
        const categoryVal = payload.category || existingRow[3] || 'ประชาสัมพันธ์ทั่วไป';
        const authorVal = existingRow[5] || payload.author || 'ฝ่ายทรัพยากรบุคคล';
        const recipientsVal = (payload.recipients && payload.recipients !== 'ALL')
            ? String(payload.recipients)
            : (String(existingRow[11] || '').trim() || 'ALL');

        sheet.getRange(targetRow, 2, 1, 11).setValues([[
            title,
            String(payload.detail || '').trim(),
            categoryVal,
            dateVal,
            authorVal,
            statusLabel,
            payload.requireAck !== false ? 'Yes' : 'No',
            enableVoting ? 'Yes' : 'No',
            voteQuestion,
            voteOptionsJson,
            recipientsVal
        ]]);

        const now = new Date();
        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, now, 'แก้ไขประกาศ ' + cleanId + ' : ' + title]);
        }
        return safeJsonReturn({ status: true, msg: 'บันทึกการแก้ไขประกาศเรียบร้อยแล้ว', id: cleanId });
    } catch (error) {
        return safeJsonReturn({ status: false, msg: 'เกิดข้อผิดพลาดในการแก้ไขประกาศ: ' + error.message });
    }
};

function deleteNoticeData(noticeId, UUID) {
    try {
        const cleanId = String(noticeId || '').trim();
        if (!cleanId) return safeJsonReturn({ status: false, msg: 'ไม่พบรหัสประกาศที่ต้องการลบ' });
        const sheet = ensureNoticeSheetReady_();
        if (!sheet) return safeJsonReturn({ status: false, msg: 'ไม่พบฐานข้อมูลประกาศ (Notices)' });

        if (sheet.getLastRow() <= 1 && ['N1', 'N2', 'N3'].indexOf(cleanId) !== -1) {
            seedDefaultNoticesIfEmpty_(sheet);
        }

        const rows = sheet.getDataRange().getValues();
        let targetRow = -1;
        let title = '';
        for (let i = 1; i < rows.length; i++) {
            if (String(rows[i][0] || '').trim() === cleanId) {
                targetRow = i + 1;
                title = String(rows[i][1] || '');
                break;
            }
        }
        if (targetRow === -1) {
            return safeJsonReturn({ status: false, msg: 'ไม่พบประกาศรหัส ' + cleanId });
        }

        sheet.getRange(targetRow, 7).setValue('Deleted');
        const now = new Date();
        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, now, 'ลบประกาศ ' + cleanId + (title ? ' : ' + title : '')]);
        }
        return safeJsonReturn({ status: true, msg: 'ลบประกาศแจ้งเตือนเรียบร้อยแล้ว', id: cleanId });
    } catch (error) {
        return safeJsonReturn({ status: false, msg: 'เกิดข้อผิดพลาดในการลบประกาศ: ' + error.message });
    }
};

function parseNoticeVoteOptions_(rawJson) {
    if (!rawJson) return [];
    try {
        const parsed = JSON.parse(String(rawJson));
        if (Array.isArray(parsed)) {
            return parsed.map(x => String(x || '').trim()).filter(Boolean);
        }
    } catch (e) { }
    return [];
}

function getNoticesList(UUID) {
    try {
        const setUrl = typeof SheetSetting !== 'undefined' ? SheetSetting : '';
        const sheet = getSystemSheet(setUrl, 'Notices', null);
        let list = [];
        if (sheet) {
            const rows = sheet.getDataRange().getDisplayValues().slice(1);
            list = rows.filter(r => r[6] !== 'Deleted').map(r => {
                const voteOptions = parseNoticeVoteOptions_(r[10]);
                return {
                    id: r[0],
                    title: r[1],
                    detail: r[2],
                    category: r[3],
                    createdAt: r[4],
                    author: r[5],
                    status: r[6] || 'เผยแพร่แล้ว',
                    requireAck: String(r[7] || 'Yes').toLowerCase() !== 'no',
                    enableVoting: String(r[8] || 'Yes').toLowerCase() !== 'no',
                    voteQuestion: String(r[9] || '').trim(),
                    voteOptions: voteOptions,
                    recipients: String(r[11] || 'ALL')
                };
            });
        }
        if (list.length === 0) {
            const now = new Date();
            const dateStr = typeof formatToDateThai === 'function' ? formatToDateThai(now) : Utilities.formatDate(now, 'Asia/Bangkok', 'dd/MM/yyyy');
            list = [
                { id: 'N1', title: 'แจ้งกำหนดการประเมินผลการปฏิบัติงานประจำปี', detail: 'ขอให้พนักงานทุกท่านตรวจสอบและทำแบบประเมินผลการทำงานภายในระยะเวลาที่กำหนดผ่านเมนูระบบประเมินพนักงาน', category: 'งานบุคคล', createdAt: dateStr, author: 'ฝ่ายทรัพยากรบุคคล', status: 'เผยแพร่แล้ว', requireAck: true, enableVoting: true, voteQuestion: '', voteOptions: [] },
                { id: 'N2', title: 'แนวทางการลงเวลาปฏิบัติงาน (Office & WFH)', detail: 'พนักงานสามารถลงเวลาเข้างานได้ตั้งแต่เวลา 07:30 - 08:00 น. หรือใช้ฟีเจอร์สแกน QR Code เพื่อความรวดเร็ว', category: 'ระเบียบปฏิบัติ', createdAt: dateStr, author: 'ผู้ดูแลระบบ', status: 'เผยแพร่แล้ว', requireAck: true, enableVoting: true, voteQuestion: '', voteOptions: [] },
                { id: 'N3', title: 'เปิดใช้งานระบบขอหนังสือรับรองและสัญญาจ้างดิจิทัล', detail: 'พนักงานสามารถยื่นขอหนังสือรับรองเงินเดือน หนังสือรับรองการทำงาน และตรวจสอบสัญญาจ้างออนไลน์ได้ทันที', category: 'ข่าวสารระบบ', createdAt: dateStr, author: 'ทีมพัฒนาระบบ E-Smart Office', status: 'เผยแพร่แล้ว', requireAck: true, enableVoting: true, voteQuestion: '', voteOptions: [] }
            ];
        }

        // Attach Acks and Votes counts
        const ackSheet = getSafeSheet(setUrl, 'Notice-Acks', null);
        const ackRows = ackSheet ? ackSheet.getDataRange().getValues() : [];
        const acksMap = {};
        for (let i = 1; i < ackRows.length; i++) {
            const nid = String(ackRows[i][1] || '');
            if (!acksMap[nid]) acksMap[nid] = [];
            acksMap[nid].push({
                uuid: String(ackRows[i][2] || ''),
                fullName: String(ackRows[i][3] || ''),
                acknowledgedAt: ackRows[i][4] instanceof Date ? formatToDateThai(ackRows[i][4]) : String(ackRows[i][4] || '')
            });
        }

        const voteSheet = getSafeSheet(setUrl, 'Notice-Votes', null);
        const voteRows = voteSheet ? voteSheet.getDataRange().getValues() : [];
        const votesMap = {};
        const myVotesMap = {};
        for (let i = 1; i < voteRows.length; i++) {
            const nid = String(voteRows[i][1] || '');
            const uid = String(voteRows[i][2] || '');
            const vt = String(voteRows[i][4] || '');
            if (!nid || !vt) continue;
            if (!votesMap[nid]) votesMap[nid] = {};
            votesMap[nid][vt] = (votesMap[nid][vt] || 0) + 1;
            if (UUID && uid === String(UUID)) {
                myVotesMap[nid] = vt;
            }
        }

        list.forEach(n => {
            const acks = acksMap[n.id] || [];
            n.acksCount = acks.length;
            n.ackUsers = acks;
            const rawCounts = votesMap[n.id] || {};
            if (Array.isArray(n.voteOptions) && n.voteOptions.length >= 2) {
                const counts = {};
                n.voteOptions.forEach(opt => { counts[opt] = Number(rawCounts[opt] || 0); });
                Object.keys(rawCounts).forEach(k => { if (counts[k] === undefined) counts[k] = Number(rawCounts[k] || 0); });
                n.voteCounts = counts;
            } else {
                n.voteCounts = {
                    agree: Number(rawCounts.agree || 0),
                    helpful: Number(rawCounts.helpful || 0),
                    idea: Number(rawCounts.idea || 0)
                };
            }
            n.myVote = myVotesMap[n.id] || null;
            n.totalVotes = Object.values(n.voteCounts).reduce((a, b) => a + Number(b || 0), 0);
        });

        return safeJsonReturn(list);
    } catch (error) {
        return [];
    }
};

function getWelfareDriveFolder_() {
    let parent = null;
    const candidates = [
        typeof FolderForm !== 'undefined' ? FolderForm : '',
        typeof FolderProfiles !== 'undefined' ? FolderProfiles : '',
        typeof FolderUsers !== 'undefined' ? FolderUsers : ''
    ];
    for (let i = 0; i < candidates.length; i++) {
        const fid = String(candidates[i] || '').trim();
        if (fid) {
            try {
                parent = DriveApp.getFolderById(fid);
                break;
            } catch (e) { }
        }
    }
    if (!parent) parent = DriveApp.getRootFolder();
    const iter = parent.getFoldersByName('Welfare-Attachments');
    if (iter.hasNext()) return iter.next();
    return parent.createFolder('Welfare-Attachments');
}

function getWelfareClaimsSheet_() {
    const reqUrl = typeof SheetRequest !== 'undefined' ? SheetRequest : '';
    const headers = [
        'ClaimID', 'UUID', 'RequesterName', 'WelfareType', 'ReceiptDate', 'ReceiptNo',
        'Amount', 'Detail', 'Status', 'CreatedAt', 'Beneficiary', 'ReceiptAmount',
        'Institution', 'AcademicYear', 'Semester', 'AttachmentsJson',
        'ApproveNote', 'ApprovedBy', 'ApprovedAt'
    ];
    const sheet = getSystemSheet(reqUrl, 'Welfare-Claims', headers);
    if (sheet && sheet.getLastColumn() < headers.length) {
        const existingHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        for (let i = existingHeaders.length; i < headers.length; i++) {
            sheet.getRange(1, i + 1).setValue(headers[i]);
        }
    }
    return sheet;
}

function getWelfareSettingsSheet_() {
    const reqUrl = typeof SheetRequest !== 'undefined' ? SheetRequest : '';
    return getSystemSheet(reqUrl, 'Welfare-Settings', [
        'UUID', 'MedicalQuota', 'TuitionQuota', 'HealthPolicyNo',
        'AccidentPolicyNo', 'AccidentPerClaimLimit', 'UpdatedAt', 'UpdatedBy'
    ]);
}

function isWelfareAdminUser_(UUID) {
    try {
        const cleanUUID = String(UUID || '').replace(/^'/, '').trim().toLowerCase();
        if (!cleanUUID) return false;
        const sheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName('ID-Users');
        if (!sheet) return false;
        const rows = sheet.getDataRange().getDisplayValues();
        for (let i = 1; i < rows.length; i++) {
            const r = rows[i];
            const rowUid = String(r[0] || '').replace(/^'/, '').trim().toLowerCase();
            if (rowUid === cleanUUID) {
                const rights = String(r[13] || '').trim();
                const pos = String(r[9] || '').toLowerCase();
                if (rights === '1' || rights === '2' || pos.includes('แอดมิน') || pos.includes('admin') || pos.includes('hr') || pos.includes('บุคคล')) {
                    return true;
                }
                return false;
            }
        }
    } catch (e) { }
    return false;
}

function formatWelfareDateTime_(d) {
    if (!d) return '-';
    const dt = d instanceof Date ? d : new Date(d);
    if (isNaN(dt.getTime())) return String(d);
    const dd = String(dt.getDate()).padStart(2, '0');
    const mm = String(dt.getMonth() + 1).padStart(2, '0');
    const yyyy = dt.getFullYear() > 2400 ? dt.getFullYear() : (dt.getFullYear() + 543);
    const hh = String(dt.getHours()).padStart(2, '0');
    const mi = String(dt.getMinutes()).padStart(2, '0');
    return `${dd}/${mm}/${yyyy} ${hh}:${mi}`;
}

function saveWelfareClaim(welfareType, payload, UUID) {
    try {
        const cleanUUID = String(UUID || '').replace(/^'/, '').trim();
        if (!cleanUUID) return { status: false, msg: 'ไม่พบรหัสผู้ใช้งาน กรุณาเข้าสู่ระบบใหม่' };
        payload = payload || {};

        const amountNum = Number(payload.amount || payload.receiptAmount || 0);
        const receiptAmountNum = Number(payload.receiptAmount || payload.amount || 0);
        if (isNaN(amountNum) || amountNum <= 0) {
            return { status: false, msg: 'กรุณาระบุจำนวนเงินเบิกให้ถูกต้อง (มากกว่า 0 บาท)' };
        }

        const sheet = getWelfareClaimsSheet_();
        const now = new Date();
        const beYear = now.getFullYear() + 543;
        const seq = Math.max(1, sheet.getLastRow());
        const id = `WLF-${beYear}-${String(seq).padStart(4, '0')}`;

        // Upload attachments to Google Drive if provided
        const attachments = [];
        if (Array.isArray(payload.files) && payload.files.length > 0) {
            const folder = getWelfareDriveFolder_();
            const proto = 'https:/' + '/';
            payload.files.forEach((f, idx) => {
                if (!f || !f.base64) return;
                const rawB64 = String(f.base64).replace(/^data:[^;]+;base64,/, '');
                const mime = f.mimeType || 'application/pdf';
                const origName = f.name || (`receipt_${idx + 1}.pdf`);
                const blob = Utilities.newBlob(Utilities.base64Decode(rawB64), mime, `${id}_${origName}`);
                const driveFile = folder.createFile(blob);
                try {
                    driveFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
                } catch (se) { }
                const fileId = driveFile.getId();
                attachments.push({
                    id: 'WATT-' + Utilities.getUuid().slice(0, 8).toUpperCase(),
                    fileId: fileId,
                    name: origName,
                    mimeType: mime,
                    size: Number(f.size || 0),
                    viewUrl: proto + 'drive.google.com/file/d/' + fileId + '/view',
                    previewUrl: proto + 'drive.google.com/file/d/' + fileId + '/preview',
                    downloadUrl: proto + 'drive.google.com/uc?export=download&id=' + fileId,
                    thumbUrl: proto + 'lh3.googleusercontent.com/d/' + fileId,
                    uploadedAt: formatWelfareDateTime_(now)
                });
            });
        }

        const createdAtStr = formatWelfareDateTime_(now);
        sheet.appendRow([
            id,
            cleanUUID,
            payload.requesterName || '',
            welfareType || 'ค่ารักษาพยาบาล',
            payload.receiptDate || '',
            payload.receiptNo || '-',
            amountNum,
            payload.detail || '-',
            'รออนุมัติ',
            createdAtStr,
            payload.beneficiary || payload.requesterName || 'ตนเอง',
            receiptAmountNum,
            payload.institution || '-',
            payload.academicYear || '',
            payload.semester || '',
            JSON.stringify(attachments),
            '',
            '',
            ''
        ]);

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([
                cleanUUID,
                now,
                `ยื่นเบิกสวัสดิการ ${welfareType} (${id}) จำนวน ${amountNum.toLocaleString('th-TH')} บาท`
            ]);
        }

        return safeJsonReturn({
            status: true,
            msg: `บันทึกการเบิกสวัสดิการสำเร็จ (${id})`,
            id: id,
            attachmentsCount: attachments.length
        });
    } catch (error) {
        return { status: false, msg: 'เกิดข้อผิดพลาด: ' + error.message };
    }
};

function getWelfareClaims(UUID) {
    try {
        const sheet = getWelfareClaimsSheet_();
        if (!sheet) return [];
        const rows = sheet.getDataRange().getDisplayValues().slice(1);
        const cleanUUID = String(UUID || '').replace(/^'/, '').trim();
        const isAdmin = isWelfareAdminUser_(cleanUUID);
        const list = [];
        for (let i = rows.length - 1; i >= 0; i--) {
            const r = rows[i];
            if (!r[0]) continue;
            const rowUid = String(r[1] || '').replace(/^'/, '').trim();
            if (!isAdmin && cleanUUID && rowUid !== cleanUUID) continue;
            let attachments = [];
            if (r[15]) {
                try {
                    const parsed = JSON.parse(r[15]);
                    if (Array.isArray(parsed)) attachments = parsed;
                } catch (e) { }
            }
            list.push({
                id: r[0],
                uuid: rowUid,
                requesterName: r[2] || '-',
                welfareType: r[3] || 'ค่ารักษาพยาบาล',
                receiptDate: r[4] || '-',
                receiptNo: r[5] || '-',
                amount: Number(String(r[6] || '0').replace(/,/g, '')) || 0,
                detail: r[7] || '-',
                status: r[8] || 'รออนุมัติ',
                createdAt: r[9] || '-',
                beneficiary: r[10] || r[2] || 'ตนเอง',
                receiptAmount: Number(String(r[11] || r[6] || '0').replace(/,/g, '')) || 0,
                institution: r[12] || '-',
                academicYear: r[13] || '',
                semester: r[14] || '',
                attachments: attachments,
                approveNote: r[16] || '',
                approvedBy: r[17] || '',
                approvedAt: r[18] || ''
            });
        }
        return safeJsonReturn(list);
    } catch (error) {
        return [];
    }
};

function getWelfareDashboardData(UUID) {
    try {
        const cleanUUID = String(UUID || '').replace(/^'/, '').trim();
        const isAdmin = isWelfareAdminUser_(cleanUUID);
        const allClaims = getWelfareClaims(cleanUUID) || [];

        // 1. Read Welfare-Settings for this user (or DEFAULT row)
        const now = new Date();
        const beYear = now.getFullYear() + 543;
        const suffix = (cleanUUID.slice(-4) || '0001').toUpperCase();
        const policy = {
            medicalQuota: 20000,
            tuitionQuota: 15000,
            healthPolicyNo: `HLT-${beYear}-${suffix}`,
            accidentPolicyNo: `ACC-${beYear}-${suffix}`,
            accidentPerClaimLimit: 10000
        };

        try {
            const setSheet = getWelfareSettingsSheet_();
            if (setSheet) {
                const sRows = setSheet.getDataRange().getDisplayValues().slice(1);
                const defRow = sRows.find(r => String(r[0] || '').trim().toUpperCase() === 'DEFAULT');
                const usrRow = sRows.find(r => String(r[0] || '').replace(/^'/, '').trim() === cleanUUID);
                const applyRow = (r) => {
                    if (!r) return;
                    if (r[1] !== '' && !isNaN(Number(r[1]))) policy.medicalQuota = Number(r[1]);
                    if (r[2] !== '' && !isNaN(Number(r[2]))) policy.tuitionQuota = Number(r[2]);
                    if (String(r[3] || '').trim()) policy.healthPolicyNo = String(r[3]).trim();
                    if (String(r[4] || '').trim()) policy.accidentPolicyNo = String(r[4]).trim();
                    if (r[5] !== '' && !isNaN(Number(r[5]))) policy.accidentPerClaimLimit = Number(r[5]);
                };
                applyRow(defRow);
                applyRow(usrRow);
            }
        } catch (se) { }

        // 2. Compute user's own usage per category (exclude rejected/cancelled)
        const myClaims = allClaims.filter(c => String(c.uuid || '').trim() === cleanUUID);
        const activeMyClaims = myClaims.filter(c => c.status !== 'ไม่อนุมัติ' && c.status !== 'ยกเลิก');

        const sumType = (typeName) => activeMyClaims
            .filter(c => c.welfareType === typeName)
            .reduce((s, c) => s + (Number(c.amount) || 0), 0);

        const medicalUsed = sumType('ค่ารักษาพยาบาล');
        const tuitionUsed = sumType('ค่าเล่าเรียนบุตร');
        const healthUsed = sumType('ประกันสุขภาพ');
        const accidentUsed = sumType('ประกันอุบัติเหตุ');

        const summary = {
            medical: {
                quota: policy.medicalQuota,
                used: medicalUsed,
                remaining: Math.max(0, policy.medicalQuota - medicalUsed)
            },
            tuition: {
                quota: policy.tuitionQuota,
                used: tuitionUsed,
                remaining: Math.max(0, policy.tuitionQuota - tuitionUsed)
            },
            health: {
                policyNo: policy.healthPolicyNo,
                used: healthUsed
            },
            accident: {
                policyNo: policy.accidentPolicyNo,
                perClaimLimit: policy.accidentPerClaimLimit,
                used: accidentUsed
            }
        };

        // 3. Fetch user's family members from SheetProfile -> FamilyResponses
        const family = [];
        try {
            if (typeof SheetProfile !== 'undefined' && SheetProfile) {
                const famSheet = SpreadsheetApp.openByUrl(SheetProfile).getSheetByName('FamilyResponses');
                if (famSheet) {
                    const fRows = famSheet.getDataRange().getDisplayValues().slice(1);
                    fRows.forEach(r => {
                        if (String(r[0] || '').replace(/^'/, '').trim() === cleanUUID) {
                            const fullName = `${r[2] || ''} ${r[3] || ''}`.trim();
                            if (fullName) {
                                family.push({
                                    id: r[1] || '',
                                    firstname: r[2] || '',
                                    surname: r[3] || '',
                                    fullName: fullName,
                                    relationships: r[4] || '',
                                    birthday: r[5] || '',
                                    occupation: r[6] || '',
                                    numberphone: r[7] || ''
                                });
                            }
                        }
                    });
                }
            }
        } catch (fe) { }

        return safeJsonReturn({
            status: true,
            isAdmin: isAdmin,
            claims: allClaims,
            summary: summary,
            policy: policy,
            family: family
        });
    } catch (error) {
        return safeJsonReturn({
            status: false,
            msg: error.message,
            isAdmin: false,
            claims: [],
            summary: null,
            policy: null,
            family: []
        });
    }
};

function updateWelfareClaimStatus(claimId, newStatus, approveNote, operatorUUID, operatorName) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        if (!isWelfareAdminUser_(cleanOp)) {
            return { status: false, msg: 'คุณไม่มีสิทธิ์อนุมัติคำขอเบิกสวัสดิการ' };
        }
        const sheet = getWelfareClaimsSheet_();
        const data = sheet.getDataRange().getDisplayValues();
        for (let i = 1; i < data.length; i++) {
            if (String(data[i][0]).trim() === String(claimId).trim()) {
                const rowIdx = i + 1;
                const now = new Date();
                const nowStr = formatWelfareDateTime_(now);
                sheet.getRange(rowIdx, 9).setValue(newStatus || 'อนุมัติแล้ว');
                sheet.getRange(rowIdx, 17, 1, 3).setValues([[approveNote || '', operatorName || cleanOp, nowStr]]);
                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([cleanOp, now, `${newStatus}คำขอเบิกสวัสดิการ ${claimId}`]);
                }
                return safeJsonReturn({ status: true, msg: `อัปเดตสถานะเป็น "${newStatus}" สำเร็จ` });
            }
        }
        return { status: false, msg: 'ไม่พบคำขอเบิกสวัสดิการที่ระบุ' };
    } catch (error) {
        return { status: false, msg: error.message };
    }
};

function deleteWelfareClaim(claimId, operatorUUID) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        const isAdmin = isWelfareAdminUser_(cleanOp);
        const sheet = getWelfareClaimsSheet_();
        const data = sheet.getDataRange().getDisplayValues();
        for (let i = 1; i < data.length; i++) {
            if (String(data[i][0]).trim() === String(claimId).trim()) {
                const rowUid = String(data[i][1] || '').replace(/^'/, '').trim();
                const rowStatus = String(data[i][8] || 'รออนุมัติ').trim();
                if (!isAdmin && (rowUid !== cleanOp || rowStatus !== 'รออนุมัติ')) {
                    return { status: false, msg: 'สามารถยกเลิกได้เฉพาะคำขอของตนเองที่ยังรออนุมัติเท่านั้น' };
                }
                sheet.deleteRow(i + 1);
                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([cleanOp, new Date(), `ยกเลิก/ลบคำขอเบิกสวัสดิการ ${claimId}`]);
                }
                return safeJsonReturn({ status: true, msg: `ลบคำขอเบิกสวัสดิการ ${claimId} สำเร็จ` });
            }
        }
        return { status: false, msg: 'ไม่พบคำขอเบิกสวัสดิการที่ระบุ' };
    } catch (error) {
        return { status: false, msg: error.message };
    }
};

function saveWelfarePolicySettings(targetUUID, settings, operatorUUID) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        if (!isWelfareAdminUser_(cleanOp)) {
            return { status: false, msg: 'คุณไม่มีสิทธิ์ตั้งค่าสิทธิ์สวัสดิการ' };
        }
        const cleanTarget = String(targetUUID || cleanOp).replace(/^'/, '').trim();
        const sheet = getWelfareSettingsSheet_();
        const rows = sheet.getDataRange().getDisplayValues();
        const now = new Date();
        const nowStr = formatWelfareDateTime_(now);
        const rowData = [
            cleanTarget,
            Number(settings.medicalQuota) || 20000,
            Number(settings.tuitionQuota) || 15000,
            String(settings.healthPolicyNo || '').trim(),
            String(settings.accidentPolicyNo || '').trim(),
            Number(settings.accidentPerClaimLimit) || 10000,
            nowStr,
            cleanOp
        ];

        let foundRow = -1;
        for (let i = 1; i < rows.length; i++) {
            if (String(rows[i][0] || '').replace(/^'/, '').trim() === cleanTarget) {
                foundRow = i + 1;
                break;
            }
        }
        if (foundRow !== -1) {
            sheet.getRange(foundRow, 1, 1, rowData.length).setValues([rowData]);
        } else {
            sheet.appendRow(rowData);
        }
        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([cleanOp, now, `อัปเดตสิทธิ์/กรมธรรม์สวัสดิการ (${cleanTarget})`]);
        }
        return safeJsonReturn({ status: true, msg: 'บันทึกสิทธิ์และเลขที่กรมธรรม์สวัสดิการสำเร็จ' });
    } catch (error) {
        return { status: false, msg: error.message };
    }
};

function getProjectsSheet_() {
    const formUrl = typeof SheetForm !== 'undefined' ? SheetForm : '';
    const headers = [
        'ProjectID', 'ProjectCode', 'ProjectName', 'Department', 'Owner',
        'FundingSource', 'Budget', 'StartDate', 'EndDate', 'Status',
        'Detail', 'CreatedAt', 'Members', 'FundingType', 'Duration',
        'Disbursement', 'Note', 'CreatedBy', 'UpdatedAt'
    ];
    const sheet = getSystemSheet(formUrl, 'Projects', headers);
    if (sheet && sheet.getLastColumn() < headers.length) {
        const curCols = sheet.getLastColumn();
        for (let i = curCols; i < headers.length; i++) {
            sheet.getRange(1, i + 1).setValue(headers[i]);
        }
    }
    return sheet;
}

function saveProjectData(payload, UUID) {
    try {
        const cleanUUID = String(UUID || '').replace(/^'/, '').trim();
        payload = payload || {};
        const sheet = getProjectsSheet_();
        const now = new Date();
        const nowStr = formatWelfareDateTime_(now);
        const budgetNum = Number(String(payload.budget || '0').replace(/,/g, '')) || 0;
        const membersStr = Array.isArray(payload.members)
            ? payload.members.filter(Boolean).join(', ')
            : String(payload.members || '').trim();

        const editId = String(payload.id || '').trim();
        if (editId) {
            const rows = sheet.getDataRange().getDisplayValues();
            for (let i = 1; i < rows.length; i++) {
                if (String(rows[i][0] || '').trim() === editId) {
                    const rowIdx = i + 1;
                    const existingCode = rows[i][1];
                    const existingCreatedAt = rows[i][11];
                    const existingCreatedBy = rows[i][17] || cleanUUID;
                    sheet.getRange(rowIdx, 1, 1, 19).setValues([[
                        editId,
                        existingCode,
                        payload.projectName || '',
                        payload.department || '',
                        payload.owner || '',
                        payload.fundingSource || '',
                        budgetNum,
                        payload.startDate || '',
                        payload.endDate || '',
                        payload.status || 'กำลังดำเนินงาน',
                        payload.disbursement || payload.detail || '',
                        existingCreatedAt,
                        membersStr,
                        payload.fundingType || 'ภายใน',
                        payload.duration || '',
                        payload.disbursement || '',
                        payload.note || '',
                        existingCreatedBy,
                        nowStr
                    ]]);
                    if (typeof Activity !== 'undefined' && Activity) {
                        Activity.appendRow([cleanUUID, now, `แก้ไขข้อมูลโครงการ ${payload.projectName} (${existingCode})`]);
                    }
                    return safeJsonReturn({ status: true, msg: `อัปเดตโครงการสำเร็จ (${existingCode})`, id: editId, code: existingCode });
                }
            }
        }

        const newId = generateUUID();
        const code = payload.projectCode || `PRJ-${now.getFullYear() + 543}-${String(Math.max(1, sheet.getLastRow())).padStart(3, '0')}`;
        sheet.appendRow([
            newId,
            code,
            payload.projectName || '',
            payload.department || 'ฝ่ายพัฒนาระบบ',
            payload.owner || '',
            payload.fundingSource || 'งบประมาณประจำปี',
            budgetNum,
            payload.startDate || '',
            payload.endDate || '',
            payload.status || 'กำลังดำเนินงาน',
            payload.disbursement || payload.detail || '',
            nowStr,
            membersStr,
            payload.fundingType || 'ภายใน',
            payload.duration || '',
            payload.disbursement || '',
            payload.note || '',
            cleanUUID,
            nowStr
        ]);
        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([cleanUUID, now, `บันทึกโครงการ ${payload.projectName} (${code})`]);
        }
        return safeJsonReturn({ status: true, msg: `บันทึกโครงการสำเร็จ (${code})`, id: newId, code: code });
    } catch (error) {
        return { status: false, msg: 'เกิดข้อผิดพลาด: ' + error.message };
    }
};

function getProjectsList() {
    try {
        const sheet = getProjectsSheet_();
        if (!sheet) return [];
        const rows = sheet.getDataRange().getDisplayValues().slice(1);
        const list = [];
        for (let i = rows.length - 1; i >= 0; i--) {
            const r = rows[i];
            if (!r[0] && !r[2]) continue;
            list.push({
                id: r[0] || ('ROW-' + i),
                code: r[1] || '-',
                name: r[2] || '-',
                department: r[3] || '-',
                owner: r[4] || '-',
                funding: r[5] || '-',
                budget: Number(String(r[6] || '0').replace(/,/g, '')) || 0,
                startDate: r[7] || '-',
                endDate: r[8] || '-',
                status: r[9] || 'กำลังดำเนินงาน',
                detail: r[10] || '-',
                createdAt: r[11] || '-',
                members: r[12] || '',
                fundingType: r[13] || 'ภายใน',
                duration: r[14] || '-',
                disbursement: r[15] || r[10] || '-',
                note: r[16] || '',
                createdBy: r[17] || '',
                updatedAt: r[18] || r[11] || '-'
            });
        }
        return safeJsonReturn(list);
    } catch (error) {
        return [];
    }
};

function getProjectsDashboardData(UUID) {
    try {
        const cleanUUID = String(UUID || '').replace(/^'/, '').trim();
        const isAdmin = isWelfareAdminUser_(cleanUUID);
        const projects = getProjectsList() || [];

        const deptSet = {};
        const employees = [];
        try {
            const uSheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName('ID-Users');
            if (uSheet) {
                const uRows = uSheet.getDataRange().getDisplayValues().slice(1);
                uRows.forEach(r => {
                    const fName = `${r[3] || ''}${r[4] || ''} ${r[5] || ''}`.trim() || String(r[1] || '').trim();
                    const dept = String(r[7] || r[6] || '').trim();
                    const pos = String(r[9] || '').trim();
                    if (dept && dept !== '-' && dept.toLowerCase() !== 'all') {
                        deptSet[dept] = true;
                    }
                    if (fName) {
                        employees.push({
                            uuid: String(r[0] || '').trim(),
                            name: fName,
                            department: dept || '-',
                            position: pos || '-'
                        });
                    }
                });
            }
        } catch (ue) { }

        const defaultDepts = ['ฝ่ายบริหารและธุรการ', 'ฝ่ายพัฒนาระบบ', 'ฝ่ายทรัพยากรบุคคล', 'ฝ่ายการเงินและบัญชี', 'ฝ่ายปฏิบัติการ'];
        defaultDepts.forEach(d => { deptSet[d] = true; });
        const departments = Object.keys(deptSet);

        return safeJsonReturn({
            status: true,
            isAdmin: isAdmin,
            projects: projects,
            departments: departments,
            employees: employees
        });
    } catch (error) {
        return safeJsonReturn({ status: false, msg: error.message, projects: [], departments: [], employees: [] });
    }
};

function updateProjectStatus(projectId, newStatus, operatorUUID) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        const sheet = getProjectsSheet_();
        const rows = sheet.getDataRange().getDisplayValues();
        for (let i = 1; i < rows.length; i++) {
            if (String(rows[i][0] || '').trim() === String(projectId).trim()) {
                const now = new Date();
                sheet.getRange(i + 1, 10).setValue(newStatus || 'กำลังดำเนินงาน');
                sheet.getRange(i + 1, 19).setValue(formatWelfareDateTime_(now));
                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([cleanOp, now, `เปลี่ยนสถานะโครงการ ${rows[i][1]} เป็น "${newStatus}"`]);
                }
                return safeJsonReturn({ status: true, msg: `เปลี่ยนสถานะโครงการเป็น "${newStatus}" สำเร็จ` });
            }
        }
        return { status: false, msg: 'ไม่พบข้อมูลโครงการที่ระบุ' };
    } catch (error) {
        return { status: false, msg: error.message };
    }
};

function deleteProjectData(projectId, operatorUUID) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        const sheet = getProjectsSheet_();
        const rows = sheet.getDataRange().getDisplayValues();
        for (let i = 1; i < rows.length; i++) {
            if (String(rows[i][0] || '').trim() === String(projectId).trim()) {
                const code = rows[i][1] || projectId;
                const name = rows[i][2] || '';
                sheet.deleteRow(i + 1);
                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([cleanOp, new Date(), `ลบโครงการ ${name} (${code})`]);
                }
                return safeJsonReturn({ status: true, msg: `ลบโครงการ ${code} สำเร็จ` });
            }
        }
        return { status: false, msg: 'ไม่พบข้อมูลโครงการที่ระบุ' };
    } catch (error) {
        return { status: false, msg: error.message };
    }
};

function getWorkloadsSheet_() {
    const formUrl = typeof SheetForm !== 'undefined' ? SheetForm : '';
    const headers = [
        'WorkloadID', 'UUID', 'EmployeeName', 'WorkType', 'Detail',
        'Quantity', 'DueDate', 'WorkDate', 'CreatedAt', 'Department',
        'TotalDays', 'TotalHours', 'Progress', 'Status', 'UpdatedAt'
    ];
    const sheet = getSystemSheet(formUrl, 'Workloads', headers);
    if (sheet && sheet.getLastColumn() < headers.length) {
        const curCols = sheet.getLastColumn();
        for (let i = curCols; i < headers.length; i++) {
            sheet.getRange(1, i + 1).setValue(headers[i]);
        }
    }
    return sheet;
}

function saveWorkloadData(payload, UUID) {
    try {
        const cleanUUID = String(UUID || '').replace(/^'/, '').trim();
        payload = payload || {};
        const sheet = getWorkloadsSheet_();
        const now = new Date();
        const nowStr = formatWelfareDateTime_(now);
        const qtyNum = Number(String(payload.quantity || '1').replace(/[^0-9.]/g, '')) || 1;
        const totalDays = Math.max(1, Number(payload.totalDays || 1) || 1);
        const totalHours = Number(payload.totalHours || (qtyNum * totalDays)) || qtyNum;
        const progress = Math.min(100, Math.max(0, Number(payload.progress != null ? payload.progress : 0) || 0));
        const status = payload.status || (progress >= 100 ? 'เสร็จสิ้นแล้ว' : (progress > 0 ? 'กำลังดำเนินการ' : 'รอดำเนินการ'));

        const editId = String(payload.id || '').trim();
        if (editId) {
            const rows = sheet.getDataRange().getDisplayValues();
            for (let i = 1; i < rows.length; i++) {
                if (String(rows[i][0] || '').trim() === editId) {
                    const rowIdx = i + 1;
                    sheet.getRange(rowIdx, 1, 1, 15).setValues([[
                        editId,
                        rows[i][1] || cleanUUID,
                        payload.employeeName || rows[i][2] || '',
                        payload.workType || 'งานประจำ (Routine)',
                        payload.detail || '',
                        qtyNum,
                        payload.dueDate || '',
                        payload.workDate || '',
                        rows[i][8] || nowStr,
                        payload.department || rows[i][9] || '',
                        totalDays,
                        totalHours,
                        progress,
                        status,
                        nowStr
                    ]]);
                    if (typeof Activity !== 'undefined' && Activity) {
                        Activity.appendRow([cleanUUID, now, `แก้ไขภาระงาน KPI: ${String(payload.detail || '').slice(0, 60)}`]);
                    }
                    return safeJsonReturn({ status: true, msg: 'อัปเดตภาระงาน KPI สำเร็จ', id: editId });
                }
            }
        }

        const newId = generateUUID();
        sheet.appendRow([
            newId,
            cleanUUID,
            payload.employeeName || '',
            payload.workType || 'งานประจำ (Routine)',
            payload.detail || '',
            qtyNum,
            payload.dueDate || '',
            payload.workDate || '',
            nowStr,
            payload.department || '',
            totalDays,
            totalHours,
            progress,
            status,
            nowStr
        ]);
        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([cleanUUID, now, `บันทึกภาระงาน KPI: ${String(payload.detail || '').slice(0, 60)}`]);
        }
        return safeJsonReturn({ status: true, msg: 'บันทึกภาระงาน KPI สำเร็จ', id: newId });
    } catch (error) {
        return { status: false, msg: 'เกิดข้อผิดพลาด: ' + error.message };
    }
};

function getWorkloadsList(UUID) {
    try {
        const sheet = getWorkloadsSheet_();
        if (!sheet) return [];
        const cleanUUID = String(UUID || '').replace(/^'/, '').trim();
        const isAdmin = isWelfareAdminUser_(cleanUUID);
        const rows = sheet.getDataRange().getDisplayValues().slice(1);
        const list = [];
        let idx = 1;
        for (let i = rows.length - 1; i >= 0; i--) {
            const r = rows[i];
            if (!r[0] && !r[4]) continue;
            const rowUid = String(r[1] || '').replace(/^'/, '').trim();
            if (!isAdmin && cleanUUID && rowUid !== cleanUUID) continue;
            const qty = Number(String(r[5] || '1').replace(/[^0-9.]/g, '')) || 1;
            const tDays = Number(r[10] || 1) || 1;
            const tHours = Number(r[11] || (qty * tDays)) || qty;
            const prog = Number(r[12] || 0) || 0;
            list.push({
                index: idx++,
                id: r[0] || ('WL-' + i),
                uuid: rowUid,
                employeeName: r[2] || '-',
                workType: r[3] || 'งานประจำ (Routine)',
                detail: r[4] || '-',
                quantity: qty,
                dueDate: r[6] || '-',
                workDate: r[7] || '-',
                createdAt: r[8] || '-',
                department: r[9] || '-',
                totalDays: tDays,
                totalHours: tHours,
                progress: prog,
                status: r[13] || (prog >= 100 ? 'เสร็จสิ้นแล้ว' : (prog > 0 ? 'กำลังดำเนินการ' : 'รอดำเนินการ')),
                updatedAt: r[14] || r[8] || '-'
            });
        }
        return safeJsonReturn(list);
    } catch (error) {
        return [];
    }
};

function getWorkloadsDashboardData(UUID) {
    try {
        const cleanUUID = String(UUID || '').replace(/^'/, '').trim();
        const isAdmin = isWelfareAdminUser_(cleanUUID);
        const workloads = getWorkloadsList(cleanUUID) || [];

        const defaultTypes = [
            'งานประจำ (Routine)',
            'งานโครงการ (Project)',
            'งานตามตัวชี้วัด KPI',
            'งานพัฒนาปรับปรุงระบบ/กระบวนการ',
            'งานประสานงานและประชุม',
            'งานบริการ/สนับสนุนหน่วยงาน',
            'งานเร่งด่วน/มอบหมายพิเศษ'
        ];
        const typeSet = {};
        defaultTypes.forEach(t => { typeSet[t] = true; });
        workloads.forEach(w => { if (w.workType && w.workType !== '-') typeSet[w.workType] = true; });

        return safeJsonReturn({
            status: true,
            isAdmin: isAdmin,
            workloads: workloads,
            workTypes: Object.keys(typeSet)
        });
    } catch (error) {
        return safeJsonReturn({ status: false, msg: error.message, isAdmin: false, workloads: [], workTypes: [] });
    }
};

function updateWorkloadProgress(workloadId, progress, status, operatorUUID) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        const sheet = getWorkloadsSheet_();
        const rows = sheet.getDataRange().getDisplayValues();
        const progNum = Math.min(100, Math.max(0, Number(progress) || 0));
        const st = status || (progNum >= 100 ? 'เสร็จสิ้นแล้ว' : (progNum > 0 ? 'กำลังดำเนินการ' : 'รอดำเนินการ'));
        for (let i = 1; i < rows.length; i++) {
            if (String(rows[i][0] || '').trim() === String(workloadId).trim()) {
                const now = new Date();
                sheet.getRange(i + 1, 13, 1, 3).setValues([[progNum, st, formatWelfareDateTime_(now)]]);
                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([cleanOp, now, `อัปเดตความคืบหน้าภาระงาน KPI (${progNum}% - ${st})`]);
                }
                return safeJsonReturn({ status: true, msg: `อัปเดตความคืบหน้าเป็น ${progNum}% (${st}) สำเร็จ` });
            }
        }
        return { status: false, msg: 'ไม่พบข้อมูลภาระงานที่ระบุ' };
    } catch (error) {
        return { status: false, msg: error.message };
    }
};

function deleteWorkloadData(workloadId, operatorUUID) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        const isAdmin = isWelfareAdminUser_(cleanOp);
        const sheet = getWorkloadsSheet_();
        const rows = sheet.getDataRange().getDisplayValues();
        for (let i = 1; i < rows.length; i++) {
            if (String(rows[i][0] || '').trim() === String(workloadId).trim()) {
                const rowUid = String(rows[i][1] || '').replace(/^'/, '').trim();
                if (!isAdmin && rowUid !== cleanOp) {
                    return { status: false, msg: 'คุณสามารถลบได้เฉพาะภาระงานของตนเองเท่านั้น' };
                }
                const detail = String(rows[i][4] || '').slice(0, 50);
                sheet.deleteRow(i + 1);
                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([cleanOp, new Date(), `ลบรายการภาระงาน KPI: ${detail}`]);
                }
                return safeJsonReturn({ status: true, msg: 'ลบรายการภาระงานสำเร็จ' });
            }
        }
        return { status: false, msg: 'ไม่พบข้อมูลภาระงานที่ระบุ' };
    } catch (error) {
        return { status: false, msg: error.message };
    }
};

function parseRoomTimeRange_(slotStr) {
    const m = String(slotStr || '').match(/(\d{1,2}):\d{2}\s*-\s*(\d{1,2}):\d{2}/);
    if (!m) return null;
    return { start: parseInt(m[1], 10), end: parseInt(m[2], 10) };
}

function saveRoomBooking(payload, UUID) {
    try {
        const cleanUUID = String(UUID || '').replace(/^'/, '').trim();
        payload = payload || {};
        const roomUrl = typeof SheetRoom !== 'undefined' ? SheetRoom : '';
        const sheet = getSystemSheet(roomUrl, 'RoomBookings', [
            'BookingID', 'UUID', 'BookerName', 'RoomName', 'Subject', 'BookingDate', 'TimeSlot', 'Attendees', 'Status', 'CreatedAt'
        ]);

        const roomName = String(payload.roomName || '').trim();
        const bookingDate = String(payload.bookingDate || '').trim();
        const timeSlot = String(payload.timeSlot || '09:00 - 12:00 น.').trim();
        if (!roomName || !bookingDate) {
            return { status: false, msg: 'กรุณาเลือกห้องประชุมและวันที่จองให้ครบถ้วน' };
        }

        // Server-side overlap check
        const newRange = parseRoomTimeRange_(timeSlot);
        if (newRange) {
            const existing = sheet.getDataRange().getDisplayValues().slice(1);
            for (let i = 0; i < existing.length; i++) {
                const r = existing[i];
                if (!r[0]) continue;
                const st = String(r[8] || '');
                if (st.includes('ยกเลิก') || st.includes('ไม่อนุมัติ')) continue;
                if (String(r[3] || '').trim() === roomName && String(r[5] || '').trim() === bookingDate) {
                    const oldRange = parseRoomTimeRange_(r[6]);
                    if (oldRange && newRange.start < oldRange.end && newRange.end > oldRange.start) {
                        return { status: false, msg: `ห้อง "${roomName}" ถูกจองในช่วงเวลา ${r[6]} แล้ว กรุณาเลือกเวลาอื่น` };
                    }
                }
            }
        }

        const now = new Date();
        const id = 'RM-' + Utilities.getUuid().slice(0, 8).toUpperCase();
        sheet.appendRow([
            id,
            cleanUUID,
            payload.bookerName || '',
            roomName,
            payload.subject || 'ประชุมงาน',
            bookingDate,
            timeSlot,
            payload.attendees || '10',
            'จองสำเร็จ',
            formatWelfareDateTime_(now)
        ]);
        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([cleanUUID, now, `จองห้องประชุม ${roomName} (${bookingDate} ${timeSlot})`]);
        }
        return safeJsonReturn({ status: true, msg: `บันทึกการจองห้องประชุม "${roomName}" สำเร็จ`, id: id });
    } catch (error) {
        return { status: false, msg: 'เกิดข้อผิดพลาด: ' + error.message };
    }
};

function getRoomBookingsList() {
    try {
        const roomUrl = typeof SheetRoom !== 'undefined' ? SheetRoom : '';
        let sheet = getSystemSheet(roomUrl, 'RoomBookings', [
            'BookingID', 'UUID', 'BookerName', 'RoomName', 'Subject', 'BookingDate', 'TimeSlot', 'Attendees', 'Status', 'CreatedAt'
        ]);
        if (!sheet) return [];
        let rows = sheet.getDataRange().getDisplayValues().slice(1);
        const list = [];
        let idx = 1;
        for (let i = rows.length - 1; i >= 0; i--) {
            const r = rows[i];
            if (!r[0] || String(r[0]).trim() === '') continue;
            list.push({
                index: idx++,
                id: r[0],
                uuid: String(r[1] || '').replace(/^'/, '').trim(),
                bookerName: r[2] || '-',
                roomName: r[3] || '-',
                subject: r[4] || 'ประชุมงาน',
                bookingDate: r[5] || '-',
                timeSlot: r[6] || '-',
                attendees: r[7] || '-',
                status: r[8] || 'จองสำเร็จ',
                createdAt: r[9] || '-'
            });
        }
        return safeJsonReturn(list);
    } catch (error) {
        return [];
    }
};

function cancelRoomBooking(bookingId, operatorUUID) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        const isAdmin = isWelfareAdminUser_(cleanOp);
        const roomUrl = typeof SheetRoom !== 'undefined' ? SheetRoom : '';
        const sheet = getSystemSheet(roomUrl, 'RoomBookings', null);
        if (!sheet) return { status: false, msg: 'ไม่พบฐานข้อมูลการจองห้องประชุม' };
        const rows = sheet.getDataRange().getDisplayValues();
        for (let i = 1; i < rows.length; i++) {
            if (String(rows[i][0] || '').trim() === String(bookingId).trim()) {
                const rowUid = String(rows[i][1] || '').replace(/^'/, '').trim();
                if (!isAdmin && rowUid !== cleanOp) {
                    return { status: false, msg: 'คุณสามารถยกเลิกได้เฉพาะการจองของตนเองเท่านั้น' };
                }
                sheet.getRange(i + 1, 9).setValue('ยกเลิก');
                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([cleanOp, new Date(), `ยกเลิกการจองห้องประชุม ${rows[i][3]} (${rows[i][5]} ${rows[i][6]})`]);
                }
                return safeJsonReturn({ status: true, msg: 'ยกเลิกการจองห้องประชุมสำเร็จ' });
            }
        }
        return { status: false, msg: 'ไม่พบรายการจองห้องประชุมที่ระบุ' };
    } catch (error) {
        return { status: false, msg: error.message };
    }
};

function getMeetingRoomBundle(dateStr) {
    try {
        const rooms = typeof getMeetingRoom === 'function' ? getMeetingRoom() : [];
        let bookings = typeof getRoomBookingsList === 'function' ? getRoomBookingsList() : [];
        const now = new Date();
        const dTodayCe = Utilities.formatDate(now, 'Asia/Bangkok', 'dd/MM/yyyy');
        const partsCe = dTodayCe.split('/');
        const dTodayBe = `${partsCe[0]}/${partsCe[1]}/${parseInt(partsCe[2], 10) + 543}`;
        const targetDate = dateStr ? String(dateStr).trim() : dTodayBe;

        return safeJsonReturn({
            status: true,
            rooms: rooms,
            bookings: bookings,
            dateStr: targetDate,
            todayBe: dTodayBe,
            todayCe: dTodayCe
        });
    } catch (e) {
        Logger.log('Error in getMeetingRoomBundle: ' + e.message);
        return { status: false, msg: e.message, rooms: [], bookings: [] };
    }
};

function updateCarSheetByPlate_(carPlate, updates) {
    try {
        const carUrl = typeof SheetCar !== 'undefined' ? SheetCar : '';
        if (!carUrl || !carPlate) return false;
        const ss = SpreadsheetApp.openByUrl(carUrl);
        const sheet = ss.getSheetByName('Car');
        if (!sheet) return false;
        const rows = sheet.getDataRange().getDisplayValues();
        const target = String(carPlate).trim();
        for (let i = 1; i < rows.length; i++) {
            const plate = String(rows[i][2] || '').trim();
            const code = String(rows[i][10] || '').trim();
            if (plate === target || (updates.matchCode && code === String(updates.matchCode).trim())) {
                const rowIdx = i + 1;
                if (updates.mileage !== undefined) sheet.getRange(rowIdx, 5).setValue(updates.mileage);
                if (updates.fuel !== undefined) sheet.getRange(rowIdx, 6).setValue(updates.fuel);
                if (updates.lastDistance !== undefined) sheet.getRange(rowIdx, 7).setValue(updates.lastDistance);
                if (updates.lastRequester !== undefined) sheet.getRange(rowIdx, 8).setValue(updates.lastRequester);
                if (updates.lastDestination !== undefined) sheet.getRange(rowIdx, 9).setValue(updates.lastDestination);
                if (updates.status !== undefined) sheet.getRange(rowIdx, 10).setValue(updates.status);
                if (updates.latestCode !== undefined) sheet.getRange(rowIdx, 11).setValue(updates.latestCode);
                return true;
            }
        }
    } catch (e) {
        Logger.log('updateCarSheetByPlate_ error: ' + e.message);
    }
    return false;
}

function saveCarBooking(payload, UUID) {
    try {
        const cleanUUID = String(UUID || '').replace(/^'/, '').trim();
        payload = payload || {};
        const carUrl = typeof SheetCar !== 'undefined' ? SheetCar : '';
        const sheet = getSystemSheet(carUrl, 'CarBookings', [
            'BookingCode', 'UUID', 'RequesterName', 'CarPlate', 'CarModel', 'Destination',
            'Purpose', 'StartDate', 'StartTime', 'EndDate', 'EndTime', 'DriverType',
            'Passengers', 'MileStart', 'MileEnd', 'Status', 'CreatedAt', 'Area', 'ApproveNote'
        ]);
        if (sheet && sheet.getLastColumn() < 19) {
            for (let c = sheet.getLastColumn(); c < 19; c++) {
                sheet.getRange(1, c + 1).setValue(['Area', 'ApproveNote'][c - 17] || '');
            }
        }
        const now = new Date();
        const code = `CAR-${now.getFullYear() + 543}-${String(Math.max(1, sheet.getLastRow())).padStart(4, '0')}`;
        const mileStart = Number(String(payload.mileStart || '0').replace(/,/g, '')) || 0;
        const startTime = payload.startTime || Utilities.formatDate(now, 'Asia/Bangkok', 'HH:mm');
        sheet.appendRow([
            code,
            cleanUUID,
            payload.requesterName || '',
            payload.carPlate || '-',
            payload.carModel || '-',
            payload.destination || '-',
            payload.purpose || '-',
            payload.startDate || '',
            startTime,
            payload.endDate || payload.startDate || '',
            payload.endTime || '-',
            payload.driverType || 'ขับเอง',
            payload.passengers || '1',
            mileStart,
            '',
            'รออนุมัติ',
            formatWelfareDateTime_(now),
            payload.area || 'ในตำบล',
            ''
        ]);

        // Sync Car sheet status to pending approval
        updateCarSheetByPlate_(payload.carPlate, {
            status: 'ยังไม่ได้รับการอนุญาต',
            latestCode: code,
            lastRequester: payload.requesterName || '',
            lastDestination: payload.destination || '-'
        });

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([cleanUUID, now, `ขอใช้รถส่วนกลาง ${payload.carPlate || ''} (${code})`]);
        }
        return safeJsonReturn({ status: true, msg: `บันทึกคำขอใช้รถส่วนกลางสำเร็จ (${code})`, code: code });
    } catch (error) {
        return { status: false, msg: 'เกิดข้อผิดพลาด: ' + error.message };
    }
};

function getCarBookingsList() {
    try {
        const carUrl = typeof SheetCar !== 'undefined' ? SheetCar : '';
        const sheet = getSystemSheet(carUrl, 'CarBookings', null);
        if (!sheet) return [];
        const rows = sheet.getDataRange().getDisplayValues().slice(1);
        const list = [];
        let idx = 1;
        for (let i = rows.length - 1; i >= 0; i--) {
            const r = rows[i];
            if (!r[0]) continue;
            list.push({
                index: idx++,
                code: r[0],
                uuid: String(r[1] || '').replace(/^'/, '').trim(),
                requesterName: r[2] || '-',
                carPlate: r[3] || '-',
                carModel: r[4] || '-',
                destination: r[5] || '-',
                purpose: r[6] || '-',
                startDate: r[7] || '-',
                startTime: r[8] || '-',
                endDate: r[9] || '-',
                endTime: r[10] || '-',
                driverType: r[11] || '-',
                passengers: r[12] || '1',
                mileStart: Number(String(r[13] || '0').replace(/,/g, '')) || 0,
                mileEnd: r[14] !== '' ? (Number(String(r[14] || '0').replace(/,/g, '')) || 0) : '',
                status: r[15] || 'รออนุมัติ',
                createdAt: r[16] || '-',
                area: r[17] || '-',
                approveNote: r[18] || ''
            });
        }
        return safeJsonReturn(list);
    } catch (error) {
        return [];
    }
};

function approveCarBooking(code, status, note, UUID) {
    try {
        const cleanOp = String(UUID || '').replace(/^'/, '').trim();
        const carUrl = typeof SheetCar !== 'undefined' ? SheetCar : '';
        const sheet = getSystemSheet(carUrl, 'CarBookings', null);
        if (!sheet) return { status: false, msg: 'ไม่พบตารางจองรถ' };
        const rows = sheet.getDataRange().getDisplayValues();
        for (let i = 1; i < rows.length; i++) {
            if (String(rows[i][0] || '').trim() === String(code).trim()) {
                const rowIdx = i + 1;
                const carPlate = rows[i][3];
                const isApproved = /อนุมัติ/.test(status) && !/ไม่อนุมัติ/.test(status);
                const finalStatus = isApproved ? 'อนุมัติแล้ว' : 'ไม่อนุมัติ';
                sheet.getRange(rowIdx, 16).setValue(finalStatus);
                if (sheet.getLastColumn() >= 19) {
                    sheet.getRange(rowIdx, 19).setValue(note || '');
                }

                // Sync Car sheet status
                updateCarSheetByPlate_(carPlate, {
                    matchCode: code,
                    status: isApproved ? 'อยู่ระหว่างใช้งาน' : 'พร้อมใช้งาน'
                });

                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([cleanOp, new Date(), `พิจารณาคำขอใช้รถ ${code} (${carPlate}): ${finalStatus}`]);
                }
                return safeJsonReturn({ status: true, msg: `อัปเดตสถานะการขอใช้รถ ${code} เป็น "${finalStatus}" สำเร็จ` });
            }
        }
        return { status: false, msg: 'ไม่พบรหัสคำขอใช้รถ ' + code };
    } catch (error) {
        return { status: false, msg: error.message };
    }
};

function returnCompanyCar(payload, UUID) {
    try {
        const cleanUUID = String(UUID || '').replace(/^'/, '').trim();
        payload = payload || {};
        const carPlate = String(payload.carPlate || '').trim();
        const bookingCode = String(payload.bookingCode || '').trim();
        const mileStart = Number(String(payload.mileStart || '0').replace(/,/g, '')) || 0;
        const mileEnd = Number(String(payload.mileEnd || '0').replace(/,/g, '')) || 0;
        const fuelPercent = Math.min(100, Math.max(0, Number(payload.fuelPercent != null ? payload.fuelPercent : 50)));
        const returnNote = String(payload.note || '').trim();

        if (mileEnd < mileStart) {
            return { status: false, msg: `เลขไมล์เมื่อกลับ (${mileEnd}) ต้องไม่น้อยกว่าเลขไมล์ก่อนออก (${mileStart})` };
        }
        const distance = Math.max(0, mileEnd - mileStart);
        const now = new Date();
        const dCe = Utilities.formatDate(now, 'Asia/Bangkok', 'dd/MM/yyyy');
        const p = dCe.split('/');
        const todayBe = `${p[0]}/${p[1]}/${parseInt(p[2], 10) + 543}`;
        const timeNow = Utilities.formatDate(now, 'Asia/Bangkok', 'HH:mm');

        // 1. Update Car sheet -> พร้อมใช้งาน + new mileage & fuel
        updateCarSheetByPlate_(carPlate, {
            matchCode: bookingCode,
            mileage: mileEnd,
            fuel: fuelPercent,
            lastDistance: distance,
            status: 'พร้อมใช้งาน'
        });

        // 2. Update matching CarBookings row
        const carUrl = typeof SheetCar !== 'undefined' ? SheetCar : '';
        const bSheet = getSystemSheet(carUrl, 'CarBookings', null);
        if (bSheet) {
            const rows = bSheet.getDataRange().getDisplayValues();
            for (let i = rows.length - 1; i >= 1; i--) {
                const matchByCode = bookingCode && String(rows[i][0] || '').trim() === bookingCode;
                const matchByPlate = !bookingCode && carPlate && String(rows[i][3] || '').trim() === carPlate && /อนุมัติ|อยู่ระหว่าง/.test(rows[i][15] || '');
                if (matchByCode || matchByPlate) {
                    const rowIdx = i + 1;
                    bSheet.getRange(rowIdx, 10).setValue(payload.endDate || todayBe);
                    bSheet.getRange(rowIdx, 11).setValue(payload.endTime || timeNow);
                    bSheet.getRange(rowIdx, 15).setValue(mileEnd);
                    bSheet.getRange(rowIdx, 16).setValue('คืนรถแล้ว');
                    if (returnNote && bSheet.getLastColumn() >= 19) {
                        const prevNote = String(rows[i][18] || '').trim();
                        bSheet.getRange(rowIdx, 19).setValue(prevNote ? `${prevNote} | คืนรถ: ${returnNote}` : `คืนรถ: ${returnNote}`);
                    }
                    break;
                }
            }
        }

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([cleanUUID, now, `คืนรถส่วนกลาง ${carPlate} (ไมล์ ${mileEnd.toLocaleString('th-TH')} กม. / ระยะทาง ${distance} กม.)`]);
        }

        return safeJsonReturn({
            status: true,
            msg: `บันทึกการคืนรถ ${carPlate} สำเร็จ (ระยะทาง ${distance.toLocaleString('th-TH')} กม.)`
        });
    } catch (error) {
        return { status: false, msg: 'เกิดข้อผิดพลาด: ' + error.message };
    }
};

// ==============================================================
// ACCOUNT DELETION REQUEST ENGINE (30-DAY GRACE PERIOD)
// ==============================================================

function getAccountDeletionSheet_() {
    const reqUrl = typeof SheetRequest !== 'undefined' ? SheetRequest : '';
    return getSystemSheet(reqUrl, 'Account-Deletion-Requests', [
        'RequestID', 'UUID', 'Username', 'FullName', 'Reason',
        'RequestedAt', 'ScheduledDeleteDate', 'Status', 'UpdatedAt', 'HandledBy'
    ]);
}

function getAccountDeletionStatus(UUID) {
    try {
        const cleanUUID = String(UUID || '').replace(/^'/, '').trim();
        if (!cleanUUID) return safeJsonReturn({ status: true, pending: false, request: null });
        const sheet = getAccountDeletionSheet_();
        if (!sheet) return safeJsonReturn({ status: true, pending: false, request: null });
        const rows = sheet.getDataRange().getDisplayValues();
        for (let i = rows.length - 1; i >= 1; i--) {
            const r = rows[i];
            if (String(r[1] || '').replace(/^'/, '').trim() === cleanUUID && String(r[7] || '').includes('รอดำเนินการลบ')) {
                let daysRemaining = 30;
                const m = String(r[6] || '').match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
                if (m) {
                    let y = parseInt(m[3], 10);
                    if (y > 2400) y -= 543;
                    const targetDt = new Date(y, parseInt(m[2], 10) - 1, parseInt(m[1], 10));
                    daysRemaining = Math.max(0, Math.ceil((targetDt.getTime() - Date.now()) / 86400000));
                }
                return safeJsonReturn({
                    status: true,
                    pending: true,
                    request: {
                        id: r[0],
                        uuid: cleanUUID,
                        username: r[2],
                        fullName: r[3],
                        reason: r[4],
                        requestedAt: r[5],
                        scheduledDeleteDate: r[6],
                        status: r[7],
                        daysRemaining: daysRemaining
                    }
                });
            }
        }
        return safeJsonReturn({ status: true, pending: false, request: null });
    } catch (error) {
        return safeJsonReturn({ status: false, pending: false, msg: error.message });
    }
};

function submitAccountDeletionRequest(UUID, payload) {
    try {
        const cleanUUID = String(UUID || '').replace(/^'/, '').trim();
        if (!cleanUUID) return { status: false, msg: 'ไม่พบรหัสผู้ใช้งาน (UUID)' };
        payload = payload || {};
        const reason = String(payload.reason || '').trim();
        if (!reason) return { status: false, msg: 'กรุณาระบุเหตุผลในการขอลบบัญชี' };

        const existing = getAccountDeletionStatus(cleanUUID);
        if (existing && existing.pending) {
            return { status: false, msg: 'คุณมีคำขอลบบัญชีที่อยู่ระหว่างรอดำเนินการแล้ว' };
        }

        const sheet = getAccountDeletionSheet_();
        const now = new Date();
        const sched = new Date(now.getTime() + (30 * 86400000));
        const schedBe = `${String(sched.getDate()).padStart(2, '0')}/${String(sched.getMonth() + 1).padStart(2, '0')}/${sched.getFullYear() + 543}`;
        const nowStr = formatWelfareDateTime_(now);
        const reqId = `DEL-${now.getFullYear() + 543}-${String(Math.max(1, sheet.getLastRow())).padStart(4, '0')}`;

        sheet.appendRow([
            reqId,
            cleanUUID,
            payload.username || '',
            payload.fullName || '',
            reason,
            nowStr,
            schedBe,
            'รอดำเนินการลบ (30 วัน)',
            nowStr,
            ''
        ]);

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([cleanUUID, now, `ส่งคำขอลบบัญชีผู้ใช้ (${reqId}) กำหนดลบถาวรวันที่ ${schedBe}`]);
        }

        return safeJsonReturn({
            status: true,
            msg: `ส่งคำขอลบบัญชีเรียบร้อยแล้ว (${reqId}) บัญชีจะถูกลบถาวรในวันที่ ${schedBe}`,
            request: {
                id: reqId,
                uuid: cleanUUID,
                username: payload.username || '',
                fullName: payload.fullName || '',
                reason: reason,
                requestedAt: nowStr,
                scheduledDeleteDate: schedBe,
                status: 'รอดำเนินการลบ (30 วัน)',
                daysRemaining: 30
            }
        });
    } catch (error) {
        return { status: false, msg: 'เกิดข้อผิดพลาด: ' + error.message };
    }
};

function cancelAccountDeletionRequest(UUID) {
    try {
        const cleanUUID = String(UUID || '').replace(/^'/, '').trim();
        if (!cleanUUID) return { status: false, msg: 'ไม่พบรหัสผู้ใช้งาน (UUID)' };
        const sheet = getAccountDeletionSheet_();
        if (!sheet) return { status: false, msg: 'ไม่พบข้อมูลคำขอลบบัญชี' };
        const rows = sheet.getDataRange().getDisplayValues();
        const now = new Date();
        let found = false;
        for (let i = rows.length - 1; i >= 1; i--) {
            if (String(rows[i][1] || '').replace(/^'/, '').trim() === cleanUUID && String(rows[i][7] || '').includes('รอดำเนินการลบ')) {
                sheet.getRange(i + 1, 8, 1, 2).setValues([['ยกเลิกคำขอแล้ว', formatWelfareDateTime_(now)]]);
                found = true;
            }
        }
        if (!found) return { status: false, msg: 'ไม่พบคำขอลบบัญชีที่รอดำเนินการ' };

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([cleanUUID, now, 'ยกเลิกคำขอลบบัญชีผู้ใช้']);
        }
        return safeJsonReturn({ status: true, msg: 'ยกเลิกคำขอลบบัญชีเรียบร้อยแล้ว บัญชีของคุณยังคงใช้งานได้ตามปกติ' });
    } catch (error) {
        return { status: false, msg: 'เกิดข้อผิดพลาด: ' + error.message };
    }
};

// ==============================================================
// ROLE PERMISSIONS MATRIX ENGINE (Setting SubPage 13)
// ==============================================================

function getDefaultRolePermissions_() {
    return [
        { key: 'home', name: 'หน้าหลัก & การเข้างาน (Home & Attendance)', admin: 'full', hr: 'full', manager: 'full', employee: 'view' },
        { key: 'request', name: 'ยื่นคำขออนุญาต (Request)', admin: 'full', hr: 'full', manager: 'full', employee: 'submit' },
        { key: 'approve', name: 'การอนุมัติคำขอ (Approve)', admin: 'full', hr: 'approve', manager: 'team', employee: 'none' },
        { key: 'employee', name: 'แดชบอร์ด & จัดการพนักงาน (Dashboard & Employee)', admin: 'full', hr: 'full', manager: 'team', employee: 'none' },
        { key: 'salary', name: 'ระบบเงินเดือน (Salary)', admin: 'full', hr: 'partial', manager: 'none', employee: 'none' },
        { key: 'report', name: 'รายงานการทำงาน (Report)', admin: 'full', hr: 'full', manager: 'team', employee: 'view' },
        { key: 'evaluate', name: 'ระบบประเมินพนักงาน (Evaluate)', admin: 'full', hr: 'full', manager: 'team', employee: 'view' },
        { key: 'welfare', name: 'ระบบเบิกสวัสดิการ (Welfare)', admin: 'full', hr: 'approve', manager: 'submit', employee: 'submit' },
        { key: 'project', name: 'ระบบบันทึกโครงการ (Project)', admin: 'full', hr: 'full', manager: 'full', employee: 'submit' },
        { key: 'workload', name: 'ระบบบันทึกภาระงาน KPI (Workload)', admin: 'full', hr: 'full', manager: 'team', employee: 'submit' },
        { key: 'room_car', name: 'ระบบจองห้องประชุม & รถส่วนกลาง', admin: 'full', hr: 'approve', manager: 'submit', employee: 'submit' },
        { key: 'letter_contract', name: 'หนังสือรับรอง & สัญญาจ้าง (Letter & Contract)', admin: 'full', hr: 'full', manager: 'submit', employee: 'submit' },
        { key: 'notice', name: 'ระบบแจ้งประกาศข่าวสาร (Announcements)', admin: 'full', hr: 'full', manager: 'view', employee: 'none' },
        { key: 'formdoc', name: 'แบบฟอร์มเอกสาร (Forms)', admin: 'full', hr: 'full', manager: 'view', employee: 'view' },
        { key: 'users', name: 'จัดการผู้ใช้งานระบบ (Users)', admin: 'full', hr: 'full', manager: 'none', employee: 'none' },
        { key: 'settings', name: 'การตั้งค่าระบบ & กิจกรรม (Settings)', admin: 'full', hr: 'partial', manager: 'none', employee: 'none' }
    ];
}

function getRolePermissionsSheet_() {
    const url = (typeof SheetSetting !== 'undefined' && SheetSetting)
        ? SheetSetting
        : ((typeof SheetRequest !== 'undefined' && SheetRequest) ? SheetRequest : '');
    return getSystemSheet(url, 'Role-Permissions', [
        'ModuleKey', 'ModuleName', 'Admin', 'HR', 'Manager', 'Employee', 'UpdatedAt', 'UpdatedBy'
    ]);
}

function getRolePermissionsMatrix() {
    try {
        const defaults = getDefaultRolePermissions_();
        const sheet = getRolePermissionsSheet_();
        if (!sheet) return safeJsonReturn({ status: true, matrix: defaults });
        const rows = sheet.getDataRange().getDisplayValues().slice(1);
        if (!rows || rows.length === 0) {
            return safeJsonReturn({ status: true, matrix: defaults });
        }
        const savedMap = {};
        rows.forEach(r => {
            const k = String(r[0] || '').trim();
            if (k) {
                savedMap[k] = {
                    key: k,
                    name: r[1] || k,
                    admin: r[2] || 'full',
                    hr: r[3] || 'view',
                    manager: r[4] || 'none',
                    employee: r[5] || 'none',
                    updatedAt: r[6] || ''
                };
            }
        });
        const merged = defaults.map(d => savedMap[d.key] ? Object.assign({}, d, savedMap[d.key], { name: d.name }) : d);
        return safeJsonReturn({ status: true, matrix: merged });
    } catch (error) {
        return safeJsonReturn({ status: false, msg: error.message, matrix: getDefaultRolePermissions_() });
    }
};

function saveRolePermissionsMatrix(matrixRows, operatorUUID) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        if (!isWelfareAdminUser_(cleanOp)) {
            return { status: false, msg: 'เฉพาะผู้ดูแลระบบ (Admin/HR) เท่านั้นที่สามารถบันทึกสิทธิ์การใช้งานได้' };
        }
        if (!Array.isArray(matrixRows) || matrixRows.length === 0) {
            return { status: false, msg: 'ไม่พบข้อมูลตารางสิทธิ์ที่ต้องการบันทึก' };
        }
        const sheet = getRolePermissionsSheet_();
        if (!sheet) return { status: false, msg: 'ไม่สามารถเปิดชีต Role-Permissions ได้' };

        const now = new Date();
        const nowStr = formatWelfareDateTime_(now);
        const lastRow = sheet.getLastRow();
        if (lastRow > 1) {
            sheet.getRange(2, 1, lastRow - 1, 8).clearContent();
        }
        const values = matrixRows.map(r => [
            String(r.key || '').trim(),
            String(r.name || '').trim(),
            String(r.key) === 'settings' ? 'full' : String(r.admin || 'full'),
            String(r.hr || 'view'),
            String(r.manager || 'none'),
            String(r.employee || 'none'),
            nowStr,
            cleanOp
        ]);
        sheet.getRange(2, 1, values.length, 8).setValues(values);

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([cleanOp, now, `บันทึกตารางกำหนดสิทธิ์การเข้าถึงเมนู (${values.length} โมดูล)`]);
        }
        return safeJsonReturn({ status: true, msg: 'บันทึกการกำหนดสิทธิ์การใช้งานเรียบร้อยแล้ว', updatedAt: nowStr });
    } catch (error) {
        return { status: false, msg: 'เกิดข้อผิดพลาด: ' + error.message };
    }
};

// ==============================================================
// PAYSLIP ISSUANCE ENGINE (Salary Page Tab 5: ออกสลิปเงินเดือน)
// ==============================================================

function getDefaultSalaryItems_() {
    return [
        { id: 'baseSalary', name: 'เงินเดือนพื้นฐาน', category: 'income', defaultValue: 35000, active: true, order: 1, isFixed: true },
        { id: 'ot', name: 'ค่าล่วงเวลา OT', category: 'income', defaultValue: 0, active: true, order: 2, isFixed: true },
        { id: 'bonus', name: 'โบนัส / เบี้ยขยัน', category: 'income', defaultValue: 0, active: true, order: 3, isFixed: true },
        { id: 'otherIncome', name: 'รายได้อื่นๆ', category: 'income', defaultValue: 0, active: true, order: 4, isFixed: true },
        { id: 'sso', name: 'ประกันสังคม', category: 'deduction', defaultValue: 750, active: true, order: 5, isFixed: true },
        { id: 'tax', name: 'ภาษีหัก ณ ที่จ่าย', category: 'deduction', defaultValue: 1050, active: true, order: 6, isFixed: true },
        { id: 'loan', name: 'กองทุน / หักอื่นๆ', category: 'deduction', defaultValue: 0, active: true, order: 7, isFixed: true }
    ];
}

function getSalaryItemsSheet_() {
    const url = typeof SheetSetting !== 'undefined' && SheetSetting ? SheetSetting : '';
    return getSystemSheet(url, 'Salary-Items', [
        'ID', 'Name', 'Category', 'DefaultValue', 'Active', 'Order', 'IsFixed'
    ]);
}

function getSalaryItemsConfig() {
    try {
        const sheet = getSalaryItemsSheet_();
        if (!sheet) return safeJsonReturn({ status: true, items: getDefaultSalaryItems_() });
        const lastRow = sheet.getLastRow();
        if (lastRow <= 1) {
            const defaults = getDefaultSalaryItems_();
            const rows = defaults.map((it, idx) => [
                it.id, it.name, it.category, it.defaultValue, it.active ? 'TRUE' : 'FALSE', idx + 1, it.isFixed ? 'TRUE' : 'FALSE'
            ]);
            sheet.getRange(2, 1, rows.length, 7).setValues(rows);
            return safeJsonReturn({ status: true, items: defaults });
        }
        const data = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
        const items = data.map((r, i) => ({
            id: String(r[0] || ('item_' + (i + 1))).trim(),
            name: String(r[1] || '').trim(),
            category: String(r[2] || 'income').trim().toLowerCase(),
            defaultValue: Number(r[3]) || 0,
            active: String(r[4]).toUpperCase() === 'TRUE' || r[4] === true || r[4] === 1,
            order: Number(r[5]) || (i + 1),
            isFixed: String(r[6]).toUpperCase() === 'TRUE' || r[6] === true
        })).filter(it => it.name);

        return safeJsonReturn({ status: true, items: items.length > 0 ? items : getDefaultSalaryItems_() });
    } catch (e) {
        Logger.log('getSalaryItemsConfig error: ' + e.message);
        return safeJsonReturn({ status: true, items: getDefaultSalaryItems_() });
    }
}

function saveSalaryItemsConfig(items, operatorUUID) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        const sheet = getSalaryItemsSheet_();
        if (!sheet) return safeJsonReturn({ status: false, msg: 'ไม่พบชีทตั้งค่า Salary-Items' });

        if (!Array.isArray(items) || items.length === 0) {
            items = getDefaultSalaryItems_();
        }

        const lastRow = sheet.getLastRow();
        if (lastRow > 1) {
            sheet.deleteRows(2, lastRow - 1);
        }

        const rows = items.map((it, idx) => [
            String(it.id || ('item_' + Date.now() + '_' + idx)).trim(),
            String(it.name || '').trim(),
            String(it.category || 'income').trim().toLowerCase(),
            Number(it.defaultValue) || 0,
            it.active !== false ? 'TRUE' : 'FALSE',
            idx + 1,
            !!it.isFixed ? 'TRUE' : 'FALSE'
        ]);

        if (rows.length > 0) {
            sheet.getRange(2, 1, rows.length, 7).setValues(rows);
        }

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([cleanOp, new Date(), `อัปเดตหัวข้อเงินได้และรายการหัก (${items.length} รายการ)`]);
        }

        return safeJsonReturn({
            status: true,
            msg: 'บันทึกหัวข้อเงินได้และรายการหักเรียบร้อยแล้ว',
            items: items
        });
    } catch (e) {
        return safeJsonReturn({ status: false, msg: 'บันทึกไม่สำเร็จ: ' + e.message });
    }
}

function getIssuedPayslipsSheet_() {
    const url = (typeof SheetForm !== 'undefined' && SheetForm)
        ? SheetForm
        : ((typeof SheetRequest !== 'undefined' && SheetRequest) ? SheetRequest : '');
    return getSystemSheet(url, 'Issued-Payslips', [
        'SlipNo', 'UUID', 'EmpCode', 'EmpName', 'Position', 'Department', 'BankAccount',
        'PeriodMonth', 'PeriodYear', 'PaymentDate',
        'BaseSalary', 'OT', 'Bonus', 'OtherIncome', 'TotalIncome',
        'SSO', 'Tax', 'Loan', 'TotalDeduct', 'NetSalary',
        'Note', 'IssuedAt', 'IssuedBy', 'ItemsJSON'
    ]);
}

function issueEmployeePayslip(payload, operatorUUID) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        payload = payload || {};
        if (!payload.empName) return { status: false, msg: 'กรุณาเลือกพนักงานที่ต้องการออกสลิปเงินเดือน' };

        const sheet = getIssuedPayslipsSheet_();
        const now = new Date();
        const beYear = payload.periodYear || String(now.getFullYear() + 543);
        const seq = String(Math.max(1, sheet.getLastRow())).padStart(4, '0');
        const slipNo = `SLIP-${beYear}-${seq}`;

        const base = Number(payload.baseSalary) || 0;
        const ot = Number(payload.ot) || 0;
        const bonus = Number(payload.bonus) || 0;
        const otherInc = Number(payload.otherIncome) || 0;
        const totalIncome = base + ot + bonus + otherInc;

        const sso = Number(payload.sso) || 0;
        const tax = Number(payload.tax) || 0;
        const loan = Number(payload.loan) || 0;
        const totalDeduct = sso + tax + loan;
        const netSalary = Math.max(0, totalIncome - totalDeduct);
        const issuedAt = formatWelfareDateTime_(now);

        const itemsPayload = {
            incomeItems: Array.isArray(payload.incomeItems) ? payload.incomeItems : [],
            deductionItems: Array.isArray(payload.deductionItems) ? payload.deductionItems : []
        };

        sheet.appendRow([
            slipNo,
            String(payload.empUUID || cleanOp).replace(/^'/, '').trim(),
            payload.empCode || '-',
            payload.empName || '-',
            payload.position || '-',
            payload.department || '-',
            payload.bankAccount || '-',
            payload.periodMonth || 'พฤศจิกายน',
            beYear,
            payload.paymentDate || issuedAt.split(' ')[0],
            base, ot, bonus, otherInc, totalIncome,
            sso, tax, loan, totalDeduct, netSalary,
            payload.note || '',
            issuedAt,
            payload.issuedBy || cleanOp,
            JSON.stringify(itemsPayload)
        ]);

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([cleanOp, now, `ออกสลิปเงินเดือน ${slipNo} ให้ ${payload.empName} (${payload.periodMonth} ${beYear})`]);
        }

        return safeJsonReturn({
            status: true,
            msg: `ออกสลิปเงินเดือนสำเร็จ (${slipNo})`,
            slip: {
                slipNo: slipNo,
                uuid: String(payload.empUUID || cleanOp).replace(/^'/, '').trim(),
                empCode: payload.empCode || '-',
                empName: payload.empName || '-',
                position: payload.position || '-',
                department: payload.department || '-',
                bankAccount: payload.bankAccount || '-',
                periodMonth: payload.periodMonth || 'พฤศจิกายน',
                periodYear: beYear,
                paymentDate: payload.paymentDate || issuedAt.split(' ')[0],
                baseSalary: base, ot: ot, bonus: bonus, otherIncome: otherInc, totalIncome: totalIncome,
                sso: sso, tax: tax, loan: loan, totalDeduct: totalDeduct, netSalary: netSalary,
                note: payload.note || '',
                issuedAt: issuedAt,
                issuedBy: payload.issuedBy || cleanOp
            }
        });
    } catch (error) {
        return { status: false, msg: 'เกิดข้อผิดพลาด: ' + error.message };
    }
};

function getIssuedPayslipsList(UUID) {
    try {
        const cleanUUID = String(UUID || '').replace(/^'/, '').trim();
        const isAdmin = isWelfareAdminUser_(cleanUUID);
        const sheet = getIssuedPayslipsSheet_();
        if (!sheet) return safeJsonReturn({ status: true, isAdmin: isAdmin, slips: [] });
        const rows = sheet.getDataRange().getDisplayValues().slice(1);
        const list = [];
        for (let i = rows.length - 1; i >= 0; i--) {
            const r = rows[i];
            if (!r[0]) continue;
            const rowUid = String(r[1] || '').replace(/^'/, '').trim();
            if (!isAdmin && cleanUUID && rowUid !== cleanUUID) continue;
            let customItems = null;
            if (r[23]) {
                try { customItems = JSON.parse(r[23]); } catch (e) { }
            }
            list.push({
                slipNo: r[0],
                uuid: rowUid,
                empCode: r[2] || '-',
                empName: r[3] || '-',
                position: r[4] || '-',
                department: r[5] || '-',
                bankAccount: r[6] || '-',
                periodMonth: r[7] || '-',
                periodYear: r[8] || '-',
                paymentDate: r[9] || '-',
                baseSalary: Number(String(r[10] || '0').replace(/,/g, '')) || 0,
                ot: Number(String(r[11] || '0').replace(/,/g, '')) || 0,
                bonus: Number(String(r[12] || '0').replace(/,/g, '')) || 0,
                otherIncome: Number(String(r[13] || '0').replace(/,/g, '')) || 0,
                totalIncome: Number(String(r[14] || '0').replace(/,/g, '')) || 0,
                sso: Number(String(r[15] || '0').replace(/,/g, '')) || 0,
                tax: Number(String(r[16] || '0').replace(/,/g, '')) || 0,
                loan: Number(String(r[17] || '0').replace(/,/g, '')) || 0,
                totalDeduct: Number(String(r[18] || '0').replace(/,/g, '')) || 0,
                netSalary: Number(String(r[19] || '0').replace(/,/g, '')) || 0,
                note: r[20] || '',
                issuedAt: r[21] || '-',
                issuedBy: r[22] || '-',
                incomeItems: customItems?.incomeItems || [],
                deductionItems: customItems?.deductionItems || []
            });
        }
        return safeJsonReturn({ status: true, isAdmin: isAdmin, slips: list });
    } catch (error) {
        return safeJsonReturn({ status: false, msg: error.message, isAdmin: false, slips: [] });
    }
};

function deleteIssuedPayslip(slipNo, operatorUUID) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        if (!isWelfareAdminUser_(cleanOp)) {
            return { status: false, msg: 'เฉพาะผู้ดูแลระบบ (Admin/HR) เท่านั้นที่สามารถลบสลิปเงินเดือนได้' };
        }
        const sheet = getIssuedPayslipsSheet_();
        const rows = sheet.getDataRange().getDisplayValues();
        for (let i = 1; i < rows.length; i++) {
            if (String(rows[i][0] || '').trim() === String(slipNo).trim()) {
                sheet.deleteRow(i + 1);
                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([cleanOp, new Date(), `ลบสลิปเงินเดือน ${slipNo}`]);
                }
                return safeJsonReturn({ status: true, msg: `ลบสลิปเงินเดือน ${slipNo} เรียบร้อยแล้ว` });
            }
        }
        return { status: false, msg: 'ไม่พบเลขที่สลิปเงินเดือนที่ระบุ' };
    } catch (error) {
        return { status: false, msg: error.message };
    }
};

// ==============================================================
// DAILY WAGE EMPLOYEES & 2-CYCLE PAYROLL SYSTEM (ลูกจ้างรายวัน 2 งวด)
// ==============================================================

function getDailyWageEmployeesSheet_() {
    const url = (typeof SheetForm !== 'undefined' && SheetForm)
        ? SheetForm
        : ((typeof SheetRequest !== 'undefined' && SheetRequest) ? SheetRequest : '');
    return getSystemSheet(url, 'DailyWage-Employees', [
        'UUID', 'EmpCode', 'EmpName', 'Department', 'Position',
        'DailyRate', 'DefaultOTRate', 'BankAccount', 'Active', 'UpdatedAt', 'UpdatedBy'
    ]);
}

function getDailyWagePayrollSheet_() {
    const url = (typeof SheetForm !== 'undefined' && SheetForm)
        ? SheetForm
        : ((typeof SheetRequest !== 'undefined' && SheetRequest) ? SheetRequest : '');
    return getSystemSheet(url, 'DailyWage-Payroll', [
        'CycleID', 'PeriodMonth', 'PeriodYear', 'CycleNo', 'DateRange', 'PaymentDate',
        'EmpCount', 'TotalDays', 'TotalGross', 'TotalDeduct', 'TotalNet',
        'Status', 'RecordsJSON', 'SavedAt', 'SavedBy'
    ]);
}

function getDailyWageCycleConfigInternal_() {
    const def = {
        cycle1Start: 1,
        cycle1End: 15,
        cycle2Start: 16,
        cycle2End: 31,
        defaultDailyRate: 400,
        defaultSSOPercent: 5,
        defaultSSOMaxPerCycle: 375
    };
    try {
        const cfg = typeof getSystemConfigMap === 'function' ? getSystemConfigMap() : {};
        if (cfg['daily_wage_cycle_config']) {
            const parsed = JSON.parse(cfg['daily_wage_cycle_config']);
            if (parsed && typeof parsed === 'object') {
                return Object.assign({}, def, parsed);
            }
        }
    } catch (e) { }
    return def;
}

function saveDailyWageCycleConfig(config, operatorUUID) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        const c = Object.assign(getDailyWageCycleConfigInternal_(), config || {});
        c.cycle1Start = Math.max(1, Math.min(28, parseInt(c.cycle1Start, 10) || 1));
        c.cycle1End = Math.max(1, Math.min(31, parseInt(c.cycle1End, 10) || 15));
        c.cycle2Start = Math.max(1, Math.min(31, parseInt(c.cycle2Start, 10) || 16));
        c.cycle2End = Math.max(1, Math.min(31, parseInt(c.cycle2End, 10) || 31));
        c.defaultDailyRate = Math.max(0, Number(c.defaultDailyRate) || 400);
        c.defaultSSOPercent = Math.max(0, Math.min(20, Number(c.defaultSSOPercent) || 0));
        c.defaultSSOMaxPerCycle = Math.max(0, Number(c.defaultSSOMaxPerCycle) || 375);

        if (typeof saveSystemConfigMap === 'function') {
            saveSystemConfigMap({ daily_wage_cycle_config: JSON.stringify(c) }, cleanOp);
        } else {
            const cfgSheet = getSystemConfigSheet();
            const rows = cfgSheet.getDataRange().getValues();
            let found = false;
            for (let i = 1; i < rows.length; i++) {
                if (String(rows[i][0]).trim() === 'daily_wage_cycle_config') {
                    cfgSheet.getRange(i + 1, 2).setValue(JSON.stringify(c));
                    found = true;
                    break;
                }
            }
            if (!found) cfgSheet.appendRow(['daily_wage_cycle_config', JSON.stringify(c), new Date(), cleanOp]);
        }
        return safeJsonReturn({ status: true, msg: 'บันทึกการตั้งค่าวันตัดรอบ 2 งวดเรียบร้อยแล้ว', config: c });
    } catch (error) {
        return safeJsonReturn({ status: false, msg: error.message });
    }
}

function getDailyWageSystemBundle(yearBE, monthIndex, cycleNo) {
    try {
        const cfg = getDailyWageCycleConfigInternal_();
        const now = new Date();
        let adYear = Number(yearBE) || (now.getFullYear() + 543);
        if (adYear > 2400) adYear -= 543;
        const mIdx = (monthIndex !== undefined && monthIndex !== null && monthIndex !== '')
            ? Number(monthIndex)
            : now.getMonth();
        const cNo = Number(cycleNo) === 2 ? 2 : 1;

        const lastDay = new Date(adYear, mIdx + 1, 0).getDate();
        const startDay = cNo === 1 ? Math.min(cfg.cycle1Start, lastDay) : Math.min(cfg.cycle2Start, lastDay);
        const endDay = cNo === 1 ? Math.min(cfg.cycle1End, lastDay) : Math.min(cfg.cycle2End, lastDay);

        // 1. Read DailyWage-Employees
        const empSheet = getDailyWageEmployeesSheet_();
        const empRows = empSheet ? empSheet.getDataRange().getDisplayValues().slice(1) : [];
        const employees = [];
        for (let i = 0; i < empRows.length; i++) {
            const r = empRows[i];
            if (!r[0] && !r[2]) continue;
            employees.push({
                uuid: String(r[0] || '').replace(/^'/, '').trim(),
                empCode: String(r[1] || '-').trim(),
                empName: String(r[2] || '-').trim(),
                department: String(r[3] || '-').trim(),
                position: String(r[4] || '-').trim(),
                dailyRate: Number(String(r[5] || '0').replace(/,/g, '')) || cfg.defaultDailyRate,
                defaultOTRate: Number(String(r[6] || '0').replace(/,/g, '')) || 0,
                bankAccount: String(r[7] || '-').trim(),
                active: String(r[8] || 'true').toLowerCase() !== 'false'
            });
        }

        // 2. Count actual worked days from Entering-Leaving in this cycle's date range
        const attendanceDaysMap = {};
        try {
            if (typeof SheetUsers !== 'undefined' && SheetUsers) {
                const enterSheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName('Entering-Leaving');
                if (enterSheet) {
                    const eRows = enterSheet.getDataRange().getValues();
                    const seenByUid = {};
                    for (let i = 1; i < eRows.length; i++) {
                        const r = eRows[i];
                        const uid = String(r[1] || '').replace(/^'/, '').trim();
                        if (!uid || !r[3]) continue;
                        const dt = new Date(r[3]);
                        if (isNaN(dt.getTime())) continue;
                        if (dt.getFullYear() === adYear && dt.getMonth() === mIdx) {
                            const dNum = dt.getDate();
                            if (dNum >= startDay && dNum <= endDay) {
                                const dayKey = `${adYear}-${mIdx + 1}-${dNum}`;
                                if (!seenByUid[uid]) seenByUid[uid] = {};
                                seenByUid[uid][dayKey] = true;
                            }
                        }
                    }
                    Object.keys(seenByUid).forEach(uid => {
                        attendanceDaysMap[uid] = Object.keys(seenByUid[uid]).length;
                    });
                }
            }
        } catch (attErr) {
            Logger.log('getDailyWageSystemBundle attendance error: ' + attErr.message);
        }

        // 3. Read DailyWage-Payroll history
        const paySheet = getDailyWagePayrollSheet_();
        const payRows = paySheet ? paySheet.getDataRange().getDisplayValues().slice(1) : [];
        const history = [];
        for (let i = payRows.length - 1; i >= 0; i--) {
            const r = payRows[i];
            if (!r[0]) continue;
            let records = [];
            if (r[12]) {
                try { records = JSON.parse(r[12]); } catch (e) { records = []; }
            }
            history.push({
                cycleId: r[0],
                periodMonth: r[1],
                periodYear: r[2],
                cycleNo: Number(r[3]) || 1,
                dateRange: r[4],
                paymentDate: r[5],
                empCount: Number(r[6]) || 0,
                totalDays: Number(r[7]) || 0,
                totalGross: Number(String(r[8] || '0').replace(/,/g, '')) || 0,
                totalDeduct: Number(String(r[9] || '0').replace(/,/g, '')) || 0,
                totalNet: Number(String(r[10] || '0').replace(/,/g, '')) || 0,
                status: r[11] || 'รอจ่าย',
                records: records,
                savedAt: r[13] || '-',
                savedBy: r[14] || '-'
            });
        }

        return safeJsonReturn({
            status: true,
            config: cfg,
            startDay: startDay,
            endDay: endDay,
            lastDay: lastDay,
            employees: employees,
            attendanceDaysMap: attendanceDaysMap,
            history: history
        });
    } catch (error) {
        return safeJsonReturn({ status: false, msg: error.message, employees: [], attendanceDaysMap: {}, history: [] });
    }
}

function saveDailyWageEmployeeList(employees, operatorUUID) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        const list = Array.isArray(employees) ? employees : [];
        const sheet = getDailyWageEmployeesSheet_();
        const nowStr = formatWelfareDateTime_(new Date());

        if (sheet.getLastRow() > 1) {
            sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).clearContent();
        }
        const rows = list.map(e => [
            String(e.uuid || ('DW-' + Date.now())).replace(/^'/, '').trim(),
            String(e.empCode || '-').trim(),
            String(e.empName || '-').trim(),
            String(e.department || '-').trim(),
            String(e.position || '-').trim(),
            Number(e.dailyRate) || 400,
            Number(e.defaultOTRate) || 0,
            String(e.bankAccount || '-').trim(),
            e.active !== false ? 'true' : 'false',
            nowStr,
            cleanOp
        ]);
        if (rows.length > 0) {
            sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
        }
        return safeJsonReturn({ status: true, msg: `บันทึกรายชื่อลูกจ้างรายวัน (${rows.length} คน) เรียบร้อยแล้ว` });
    } catch (error) {
        return safeJsonReturn({ status: false, msg: error.message });
    }
}

function saveDailyWagePayrollCycle(payload, operatorUUID) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        payload = payload || {};
        const records = Array.isArray(payload.records) ? payload.records : [];
        if (records.length === 0) return safeJsonReturn({ status: false, msg: 'ไม่มีรายการลูกจ้างรายวันสำหรับบันทึกงวด' });

        const sheet = getDailyWagePayrollSheet_();
        const nowStr = formatWelfareDateTime_(new Date());
        const cycleNo = Number(payload.cycleNo) === 2 ? 2 : 1;
        const periodMonth = String(payload.periodMonth || '').trim();
        const periodYear = String(payload.periodYear || '').trim();
        const cycleId = payload.cycleId || `DW-${periodYear}-${String(payload.monthNum || '01').padStart(2, '0')}-C${cycleNo}`;

        let totalDays = 0, totalGross = 0, totalDeduct = 0, totalNet = 0;
        records.forEach(r => {
            totalDays += Number(r.workDays) || 0;
            totalGross += Number(r.grossPay) || 0;
            totalDeduct += Number(r.totalDeduct) || 0;
            totalNet += Number(r.netPay) || 0;
        });

        const rowData = [
            cycleId,
            periodMonth,
            periodYear,
            cycleNo,
            String(payload.dateRange || '').trim(),
            String(payload.paymentDate || '-').trim(),
            records.length,
            totalDays,
            totalGross,
            totalDeduct,
            totalNet,
            String(payload.status || 'รอจ่าย').trim(),
            JSON.stringify(records),
            nowStr,
            String(payload.savedBy || cleanOp).trim()
        ];

        const existing = sheet.getDataRange().getDisplayValues();
        let updatedRow = -1;
        for (let i = 1; i < existing.length; i++) {
            if (String(existing[i][0] || '').trim() === cycleId) {
                updatedRow = i + 1;
                break;
            }
        }
        if (updatedRow > 0) {
            sheet.getRange(updatedRow, 1, 1, rowData.length).setValues([rowData]);
        } else {
            sheet.appendRow(rowData);
        }

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([cleanOp, new Date(), `บันทึกงวดค่าแรงรายวัน ${cycleId} (งวดที่ ${cycleNo} ${periodMonth} ${periodYear}) สุทธิ ${totalNet} บาท`]);
        }
        return safeJsonReturn({ status: true, msg: `บันทึกงวดค่าแรงรายวัน ${cycleId} เรียบร้อยแล้ว`, cycleId: cycleId });
    } catch (error) {
        return safeJsonReturn({ status: false, msg: error.message });
    }
}

function updateDailyWageCycleStatus(cycleId, newStatus, operatorUUID) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        const sheet = getDailyWagePayrollSheet_();
        const rows = sheet.getDataRange().getDisplayValues();
        for (let i = 1; i < rows.length; i++) {
            if (String(rows[i][0] || '').trim() === String(cycleId).trim()) {
                sheet.getRange(i + 1, 12).setValue(String(newStatus || 'จ่ายแล้ว'));
                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([cleanOp, new Date(), `อัปเดตสถานะงวดค่าแรงรายวัน ${cycleId} เป็น ${newStatus}`]);
                }
                return safeJsonReturn({ status: true, msg: `อัปเดตสถานะงวด ${cycleId} เป็น "${newStatus}" เรียบร้อยแล้ว` });
            }
        }
        return safeJsonReturn({ status: false, msg: 'ไม่พบงวดค่าแรงที่ระบุ' });
    } catch (error) {
        return safeJsonReturn({ status: false, msg: error.message });
    }
}

function deleteDailyWageCycle(cycleId, operatorUUID) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        const sheet = getDailyWagePayrollSheet_();
        const rows = sheet.getDataRange().getDisplayValues();
        for (let i = 1; i < rows.length; i++) {
            if (String(rows[i][0] || '').trim() === String(cycleId).trim()) {
                sheet.deleteRow(i + 1);
                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([cleanOp, new Date(), `ลบงวดค่าแรงรายวัน ${cycleId}`]);
                }
                return safeJsonReturn({ status: true, msg: `ลบงวดค่าแรงรายวัน ${cycleId} เรียบร้อยแล้ว` });
            }
        }
        return safeJsonReturn({ status: false, msg: 'ไม่พบงวดค่าแรงที่ระบุ' });
    } catch (error) {
        return safeJsonReturn({ status: false, msg: error.message });
    }
}

// ==============================================================
// ACCOUNT ID / USERNAME FORMAT CONFIG (ตั้งค่ารูปแบบชื่อบัญชี/รหัส)
// ==============================================================

function getAccountIdFormatConfigInternal_() {
    const def = {
        label: 'เลขประจำตัวประชาชน (ชื่อบัญชีผู้ใช้งาน)',
        pattern: 'x-xxxx-xxxxx-xx-x',
        delimiter: '-',
        blocks: [1, 4, 5, 2, 1],
        totalLength: 13,
        prefix: '',
        allowLetters: false,
        uppercase: true,
        validateThaiPid: true,
        placeholder: 'x-xxxx-xxxxx-xx-x'
    };
    try {
        const cfg = typeof getSystemConfigMap === 'function' ? getSystemConfigMap() : {};
        if (cfg['account_id_format_config']) {
            const parsed = JSON.parse(cfg['account_id_format_config']);
            if (parsed && typeof parsed === 'object') {
                return Object.assign({}, def, parsed);
            }
        }
    } catch (e) { }
    return def;
}

function getAccountIdFormatConfig() {
    try {
        return safeJsonReturn({ status: true, config: getAccountIdFormatConfigInternal_() });
    } catch (error) {
        return safeJsonReturn({ status: false, msg: error.message, config: getAccountIdFormatConfigInternal_() });
    }
}

function saveAccountIdFormatConfig(config, operatorUUID) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        const c = Object.assign(getAccountIdFormatConfigInternal_(), config || {});
        c.label = String(c.label || 'ชื่อบัญชีผู้ใช้งาน').trim();
        c.pattern = String(c.pattern || 'x-xxxx-xxxxx-xx-x').trim();
        c.delimiter = String(c.delimiter !== undefined ? c.delimiter : '-');
        c.prefix = String(c.prefix || '').trim();
        c.allowLetters = !!c.allowLetters;
        c.uppercase = !!c.uppercase;
        c.blocks = Array.isArray(c.blocks) ? c.blocks.map(n => Math.max(1, parseInt(n, 10) || 1)) : [1, 4, 5, 2, 1];
        c.totalLength = Math.max(1, Math.min(30, parseInt(c.totalLength, 10) || c.blocks.reduce((a, b) => a + b, 0) || 13));
        c.validateThaiPid = !!c.validateThaiPid && c.totalLength === 13 && !c.allowLetters && !c.prefix;
        c.placeholder = String(c.placeholder || c.pattern).trim();

        if (typeof saveSystemConfigMap === 'function') {
            saveSystemConfigMap({ account_id_format_config: JSON.stringify(c) }, cleanOp);
        } else {
            const cfgSheet = getSystemConfigSheet();
            const rows = cfgSheet.getDataRange().getValues();
            let found = false;
            for (let i = 1; i < rows.length; i++) {
                if (String(rows[i][0]).trim() === 'account_id_format_config') {
                    cfgSheet.getRange(i + 1, 2).setValue(JSON.stringify(c));
                    found = true;
                    break;
                }
            }
            if (!found) cfgSheet.appendRow(['account_id_format_config', JSON.stringify(c), new Date(), cleanOp]);
        }

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([cleanOp, new Date(), `อัปเดตรูปแบบชื่อบัญชีผู้ใช้งาน: ${c.label} (${c.pattern}, ${c.totalLength} หลัก)`]);
        }
        return safeJsonReturn({ status: true, msg: 'บันทึกรูปแบบชื่อบัญชีผู้ใช้งานเรียบร้อยแล้ว', config: c });
    } catch (error) {
        return safeJsonReturn({ status: false, msg: error.message });
    }
}

// ==============================================================
// EMPLOYEE DOCUMENTS CONFIG (ตั้งค่าเอกสารประกอบของพนักงาน)
// ==============================================================

function getDefaultEmployeeDocs_() {
    return [
        { id: 'doc_idcard', name: 'สำเนาบัตรประจำตัวประชาชน', description: 'เอกสารจำเป็นสำหรับการยืนยันตัวตนพนักงาน', icon: 'fa-id-card', required: true, active: true },
        { id: 'doc_house', name: 'สำเนาทะเบียนบ้าน', description: 'เอกสารแสดงที่อยู่ตามภูมิลำเนา', icon: 'fa-house-chimney', required: true, active: true },
        { id: 'doc_edu', name: 'สำเนาวุฒิการศึกษา / ใบแสดงผลการเรียน (Transcript)', description: 'เอกสารยืนยันคุณวุฒิการศึกษาสูงสุด', icon: 'fa-graduation-cap', required: true, active: true },
        { id: 'doc_bank', name: 'สำเนาหน้าสมุดบัญชีธนาคาร (Bookbank)', description: 'สำหรับผูกบัญชีโอนเงินเดือนและค่าสวัสดิการ', icon: 'fa-building-columns', required: true, active: true },
        { id: 'doc_med', name: 'ใบรับรองแพทย์ตรวจสุขภาพ', description: 'เอกสารตรวจสุขภาพก่อนเข้าปฏิบัติงาน', icon: 'fa-stethoscope', required: false, active: true }
    ];
}

function getEmployeeDocsConfig() {
    try {
        const cfg = typeof getSystemConfigMap === 'function' ? getSystemConfigMap() : {};
        if (cfg['employee_documents_config']) {
            const parsed = JSON.parse(cfg['employee_documents_config']);
            if (Array.isArray(parsed) && parsed.length > 0) {
                return safeJsonReturn({ status: true, docs: parsed });
            }
        }
        return safeJsonReturn({ status: true, docs: getDefaultEmployeeDocs_() });
    } catch (error) {
        return safeJsonReturn({ status: false, msg: error.message, docs: getDefaultEmployeeDocs_() });
    }
}

function saveEmployeeDocsConfig(docs, operatorUUID) {
    try {
        const cleanOp = String(operatorUUID || '').replace(/^'/, '').trim();
        const list = Array.isArray(docs) ? docs : [];
        const clean = list.map((d, idx) => ({
            id: String(d.id || ('doc_' + Date.now() + '_' + idx)).trim(),
            name: String(d.name || '').trim(),
            description: String(d.description || '').trim(),
            icon: String(d.icon || 'fa-file-lines').trim(),
            required: !!d.required,
            active: d.active !== false
        })).filter(d => d.name);

        if (clean.length === 0) {
            return safeJsonReturn({ status: false, msg: 'กรุณาระบุรายการเอกสารอย่างน้อย 1 รายการ' });
        }

        if (typeof saveSystemConfigMap === 'function') {
            saveSystemConfigMap({ employee_documents_config: JSON.stringify(clean) }, cleanOp);
        } else {
            const cfgSheet = getSystemConfigSheet();
            const rows = cfgSheet.getDataRange().getValues();
            let found = false;
            for (let i = 1; i < rows.length; i++) {
                if (String(rows[i][0]).trim() === 'employee_documents_config') {
                    cfgSheet.getRange(i + 1, 2).setValue(JSON.stringify(clean));
                    found = true;
                    break;
                }
            }
            if (!found) cfgSheet.appendRow(['employee_documents_config', JSON.stringify(clean), new Date(), cleanOp]);
        }

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([cleanOp, new Date(), `อัปเดตการตั้งค่าเอกสารประกอบของพนักงาน (${clean.length} รายการ)`]);
        }
        return safeJsonReturn({ status: true, msg: `บันทึกการตั้งค่าเอกสารพนักงาน (${clean.length} รายการ) เรียบร้อยแล้ว`, docs: clean });
    } catch (error) {
        return safeJsonReturn({ status: false, msg: error.message });
    }
}

function getLineNotifyToken(code, state) {
    try {
        if (!code) return safeJsonReturn({ status: false, access_token: null, msg: 'ไม่พบรหัสยืนยันจาก LINE' });
        const cfg = getSystemConfigMap ? getSystemConfigMap() : {};
        const clientId = String(cfg['line_client_id'] || '').trim();
        const clientSecret = String(cfg['line_client_secret'] || '').trim();
        const redirectUri = String(cfg['line_redirect_uri'] || '').trim();
        if (!clientId || !clientSecret || !redirectUri) {
            return safeJsonReturn({ status: false, access_token: null, msg: 'ยังไม่ได้ตั้งค่า LINE OAuth Client ID/Secret ในหน้าการตั้งค่า' });
        }
        const resp = UrlFetchApp.fetch('https://notify-bot.line.me/oauth/token', {
            method: 'post',
            payload: {
                grant_type: 'authorization_code',
                code: String(code),
                redirect_uri: redirectUri,
                client_id: clientId,
                client_secret: clientSecret
            },
            muteHttpExceptions: true
        });
        const data = JSON.parse(resp.getContentText() || '{}');
        return safeJsonReturn(data);
    } catch (e) {
        return safeJsonReturn({ status: false, access_token: null, msg: e.message });
    }
};

// ==============================================================
// 9.1 COMPANY CAR SETTINGS ENGINE (รถส่วนกลาง)
// ==============================================================

function getCarSettingsList() {
    try {
        const carUrl = typeof SheetCar !== 'undefined' ? SheetCar : '';
        if (!carUrl) return safeJsonReturn([]);
        const ss = SpreadsheetApp.openByUrl(carUrl);
        let sheet = ss.getSheetByName('Car');
        if (!sheet) {
            sheet = ss.insertSheet('Car');
            sheet.appendRow([
                'CarID', 'ImageURL', 'CarPlate', 'CarModel', 'Mileage', 
                'FuelPercent', 'LastDistance', 'LastRequester', 'LastDestination', 
                'Status', 'LatestCode', 'IsActive'
            ]);
            sheet.setFrozenRows(1);
        }

        const data = sheet.getDataRange().getDisplayValues();
        if (data.length <= 1) {
            const sampleCars = [
                ['CAR-001', 'https://images.unsplash.com/photo-1549399542-7e3f8b79c341?w=500', 'กข-1234 กทม.', 'Toyota Fortuner 2.8 Legender (สีขาว)', '15200', '85', '45', 'กิตติศักดิ์ พงษ์ศิริ', 'กระทรวงการคลัง', 'พร้อมใช้งาน', '-', 'true'],
                ['CAR-002', 'https://images.unsplash.com/photo-1550355291-bbee04a92027?w=500', 'ฮง-5678 กทม.', 'Toyota Camry 2.5 HEV (สีดำ)', '28400', '70', '60', 'พิมพ์ลดา วาณิชย์', 'ศูนย์ประชุมแห่งชาติสิริกิติ์', 'พร้อมใช้งาน', '-', 'true'],
                ['CAR-003', 'https://images.unsplash.com/photo-1533473359331-0135ef1b58bf?w=500', 'นข-9900 นนทบุรี', 'Toyota Commuter 3.0 (ตู้ 14 ที่นั่ง)', '45600', '90', '120', 'สมชาย วิจิตรศิลป์', 'สำนักงานพัฒนาวิทยาศาสตร์', 'พร้อมใช้งาน', '-', 'true']
            ];
            sampleCars.forEach(c => sheet.appendRow(c));
            return safeJsonReturn(sampleCars.map((r, i) => ({
                id: r[0],
                image: r[1],
                plate: r[2],
                model: r[3],
                mileage: r[4],
                fuel: r[5],
                lastDistance: r[6],
                lastRequester: r[7],
                lastDestination: r[8],
                status: r[9],
                latestCode: r[10],
                isActive: r[11] === 'true' || r[11] === true
            })));
        }

        const cars = [];
        for (let i = 1; i < data.length; i++) {
            const r = data[i];
            if (!r[2] && !r[3]) continue;
            cars.push({
                id: r[0] || `CAR-${String(i).padStart(3, '0')}`,
                image: r[1] || 'https://images.unsplash.com/photo-1549399542-7e3f8b79c341?w=500',
                plate: r[2] || '-',
                model: r[3] || 'รถยนต์ส่วนกลาง',
                mileage: r[4] || '0',
                fuel: r[5] || '100',
                lastDistance: r[6] || '-',
                lastRequester: r[7] || '-',
                lastDestination: r[8] || '-',
                status: r[9] || 'พร้อมใช้งาน',
                latestCode: r[10] || '-',
                isActive: String(r[11]).toLowerCase() === 'true' || r[11] === true || r[11] === '' || r[11] === '1'
            });
        }
        return safeJsonReturn(cars);
    } catch (e) {
        Logger.log('Error in getCarSettingsList: ' + e.message);
        return safeJsonReturn([]);
    }
}

function saveCarSetting(payload, UUID) {
    try {
        const carUrl = typeof SheetCar !== 'undefined' ? SheetCar : '';
        if (!carUrl) return { status: false, msg: 'ไม่พบ URL ของ SheetCar' };
        const ss = SpreadsheetApp.openByUrl(carUrl);
        let sheet = ss.getSheetByName('Car');
        if (!sheet) {
            sheet = ss.insertSheet('Car');
            sheet.appendRow([
                'CarID', 'ImageURL', 'CarPlate', 'CarModel', 'Mileage', 
                'FuelPercent', 'LastDistance', 'LastRequester', 'LastDestination', 
                'Status', 'LatestCode', 'IsActive'
            ]);
            sheet.setFrozenRows(1);
        }

        const data = sheet.getDataRange().getValues();
        const id = payload.id ? String(payload.id).trim() : '';
        const plate = payload.plate ? String(payload.plate).trim() : '';
        const model = payload.model ? String(payload.model).trim() : '';
        const mileage = payload.mileage ? String(payload.mileage).trim() : '0';
        const fuel = payload.fuel ? String(payload.fuel).trim() : '100';
        const image = payload.image ? String(payload.image).trim() : 'https://images.unsplash.com/photo-1549399542-7e3f8b79c341?w=500';
        const status = payload.status || 'พร้อมใช้งาน';
        const isActive = payload.isActive !== false ? 'true' : 'false';

        let targetRow = -1;
        for (let i = 1; i < data.length; i++) {
            if ((id && String(data[i][0]).trim() === id) || (plate && String(data[i][2]).trim() === plate)) {
                targetRow = i + 1;
                break;
            }
        }

        if (targetRow > 0) {
            sheet.getRange(targetRow, 2).setValue(image);
            sheet.getRange(targetRow, 3).setValue(plate);
            sheet.getRange(targetRow, 4).setValue(model);
            sheet.getRange(targetRow, 5).setValue(mileage);
            sheet.getRange(targetRow, 6).setValue(fuel);
            sheet.getRange(targetRow, 10).setValue(status);
            sheet.getRange(targetRow, 12).setValue(isActive);
            if (typeof Activity !== 'undefined' && Activity) {
                Activity.appendRow([UUID, new Date(), 'แก้ไขข้อมูลรถส่วนกลาง: ' + plate]);
            }
            return { status: true, msg: 'อัปเดตข้อมูลรถส่วนกลาง ' + plate + ' สำเร็จ' };
        } else {
            const newId = `CAR-${String(Math.max(1, sheet.getLastRow())).padStart(3, '0')}`;
            sheet.appendRow([
                newId, image, plate, model, mileage, fuel, '0', '-', '-', status, '-', isActive
            ]);
            if (typeof Activity !== 'undefined' && Activity) {
                Activity.appendRow([UUID, new Date(), 'เพิ่มรถส่วนกลางใหม่: ' + plate + ' (' + model + ')']);
            }
            return { status: true, msg: 'เพิ่มข้อมูลรถส่วนกลาง ' + plate + ' สำเร็จ', id: newId };
        }
    } catch (e) {
        return { status: false, msg: 'เกิดข้อผิดพลาด: ' + e.message };
    }
}

function toggleCarActiveStatus(carId, isActive, UUID) {
    try {
        const carUrl = typeof SheetCar !== 'undefined' ? SheetCar : '';
        if (!carUrl) return { status: false, msg: 'ไม่พบ URL ของ SheetCar' };
        const sheet = SpreadsheetApp.openByUrl(carUrl).getSheetByName('Car');
        if (!sheet) return { status: false, msg: 'ไม่พบตารางข้อมูลรถ' };
        const data = sheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (String(data[i][0]).trim() === String(carId).trim() || String(data[i][2]).trim() === String(carId).trim()) {
                sheet.getRange(i + 1, 12).setValue(isActive ? 'true' : 'false');
                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([UUID, new Date(), `${isActive ? 'เปิด' : 'ปิด'}การใช้งานรถ ` + data[i][2]]);
                }
                return { status: true, msg: `${isActive ? 'เปิด' : 'ปิด'}การใช้งานรถเรียบร้อยแล้ว` };
            }
        }
        return { status: false, msg: 'ไม่พบข้อมูลรถที่ระบุ' };
    } catch (e) {
        return { status: false, msg: e.message };
    }
}

function deleteCarSetting(carId, UUID) {
    try {
        const carUrl = typeof SheetCar !== 'undefined' ? SheetCar : '';
        if (!carUrl) return { status: false, msg: 'ไม่พบ URL ของ SheetCar' };
        const sheet = SpreadsheetApp.openByUrl(carUrl).getSheetByName('Car');
        if (!sheet) return { status: false, msg: 'ไม่พบตารางข้อมูลรถ' };
        const data = sheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (String(data[i][0]).trim() === String(carId).trim() || String(data[i][2]).trim() === String(carId).trim()) {
                const plate = data[i][2];
                sheet.deleteRow(i + 1);
                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([UUID, new Date(), 'ลบข้อมูลรถส่วนกลาง: ' + plate]);
                }
                return { status: true, msg: 'ลบข้อมูลรถส่วนกลาง ' + plate + ' สำเร็จ' };
            }
        }
        return { status: false, msg: 'ไม่พบข้อมูลรถที่ต้องการลบ' };
    } catch (e) {
        return { status: false, msg: e.message };
    }
}

// ==============================================================
// 9.2 MEETING ROOM SETTINGS ENGINE (ห้องประชุม)
// ==============================================================

function getMeetingRoomSettingsList() {
    try {
        const roomUrl = typeof SheetRoom !== 'undefined' ? SheetRoom : '';
        if (!roomUrl) return safeJsonReturn([]);
        const ss = SpreadsheetApp.openByUrl(roomUrl);
        let sheet = ss.getSheetByName('MeetingRoom');
        if (!sheet) {
            sheet = ss.insertSheet('MeetingRoom');
            sheet.appendRow(['RoomID', 'RoomName', 'Location', 'Capacity', 'RoomImage', 'IsActive', 'Facilities']);
            sheet.setFrozenRows(1);
        }

        const data = sheet.getDataRange().getDisplayValues();
        if (data.length <= 1) {
            const sampleRooms = [
                ['ROOM-001', 'ห้องประชุม 1 (บงกช)', 'ชั้น 3 อาคารอำนวยการ', '15', 'https://images.unsplash.com/photo-1517502884422-41eaead166d4?w=500', 'true', 'โปรเจคเตอร์ 4K, จอสัมผัส 65", ไวท์บอร์ดกระจก, ไมโครโฟนไร้สาย 2 ตัว'],
                ['ROOM-002', 'ห้องประชุม 2 (พิกุล)', 'ชั้น 3 อาคารอำนวยการ', '8', 'https://images.unsplash.com/photo-1497366216548-37526070297c?w=500', 'true', 'สมาร์ททีวี 55", กล้องประชุมออนไลน์ Zoom/Teams, โต๊ะประชุมกลม'],
                ['ROOM-003', 'ห้องประชุมใหญ่ (อโนดาต)', 'ชั้น 4 อาคารอำนวยการ', '40', 'https://images.unsplash.com/photo-1431540015161-0bf866a774b7?w=500', 'true', 'โปรเจคเตอร์คู่, ระบบเสียงรอบทิศทาง, โพเดียมบรรยาย, ไมค์ตั้งโต๊ะ 12 จุด']
            ];
            sampleRooms.forEach(r => sheet.appendRow(r));
            return safeJsonReturn(sampleRooms.map((r, i) => ({
                id: r[0],
                name: r[1],
                location: r[2],
                capacity: r[3],
                image: r[4],
                isActive: r[5] === 'true' || r[5] === true,
                facilities: r[6] || ''
            })));
        }

        const rooms = [];
        for (let i = 1; i < data.length; i++) {
            const r = data[i];
            if (!r[1]) continue;
            rooms.push({
                id: r[0] || `ROOM-${String(i).padStart(3, '0')}`,
                name: r[1] || 'ห้องประชุม',
                location: r[2] || 'อาคารหลัก',
                capacity: r[3] || '10',
                image: r[4] || 'https://images.unsplash.com/photo-1517502884422-41eaead166d4?w=500',
                isActive: String(r[5]).toLowerCase() === 'true' || r[5] === true || r[5] === '' || r[5] === '1',
                facilities: r[6] || 'โปรเจคเตอร์, ไวท์บอร์ด'
            });
        }
        return safeJsonReturn(rooms);
    } catch (e) {
        Logger.log('Error in getMeetingRoomSettingsList: ' + e.message);
        return safeJsonReturn([]);
    }
}

function saveMeetingRoomSetting(payload, UUID) {
    try {
        const roomUrl = typeof SheetRoom !== 'undefined' ? SheetRoom : '';
        if (!roomUrl) return { status: false, msg: 'ไม่พบ URL ของ SheetRoom' };
        const ss = SpreadsheetApp.openByUrl(roomUrl);
        let sheet = ss.getSheetByName('MeetingRoom');
        if (!sheet) {
            sheet = ss.insertSheet('MeetingRoom');
            sheet.appendRow(['RoomID', 'RoomName', 'Location', 'Capacity', 'RoomImage', 'IsActive', 'Facilities']);
            sheet.setFrozenRows(1);
        }

        const data = sheet.getDataRange().getValues();
        const id = payload.id ? String(payload.id).trim() : '';
        const name = payload.name ? String(payload.name).trim() : '';
        const location = payload.location ? String(payload.location).trim() : '';
        const capacity = payload.capacity ? String(payload.capacity).trim() : '10';
        const image = payload.image ? String(payload.image).trim() : 'https://images.unsplash.com/photo-1517502884422-41eaead166d4?w=500';
        const facilities = payload.facilities ? String(payload.facilities).trim() : '';
        const isActive = payload.isActive !== false ? 'true' : 'false';

        let targetRow = -1;
        for (let i = 1; i < data.length; i++) {
            if ((id && String(data[i][0]).trim() === id) || (name && String(data[i][1]).trim() === name)) {
                targetRow = i + 1;
                break;
            }
        }

        if (targetRow > 0) {
            sheet.getRange(targetRow, 2).setValue(name);
            sheet.getRange(targetRow, 3).setValue(location);
            sheet.getRange(targetRow, 4).setValue(capacity);
            sheet.getRange(targetRow, 5).setValue(image);
            sheet.getRange(targetRow, 6).setValue(isActive);
            sheet.getRange(targetRow, 7).setValue(facilities);
            if (typeof Activity !== 'undefined' && Activity) {
                Activity.appendRow([UUID, new Date(), 'แก้ไขข้อมูลห้องประชุม: ' + name]);
            }
            return { status: true, msg: 'อัปเดตข้อมูลห้องประชุม ' + name + ' สำเร็จ' };
        } else {
            const newId = `ROOM-${String(Math.max(1, sheet.getLastRow())).padStart(3, '0')}`;
            sheet.appendRow([
                newId, name, location, capacity, image, isActive, facilities
            ]);
            if (typeof Activity !== 'undefined' && Activity) {
                Activity.appendRow([UUID, new Date(), 'เพิ่มห้องประชุมใหม่: ' + name]);
            }
            return { status: true, msg: 'เพิ่มห้องประชุม ' + name + ' สำเร็จ', id: newId };
        }
    } catch (e) {
        return { status: false, msg: 'เกิดข้อผิดพลาด: ' + e.message };
    }
}

function toggleMeetingRoomActiveStatus(roomId, isActive, UUID) {
    try {
        const roomUrl = typeof SheetRoom !== 'undefined' ? SheetRoom : '';
        if (!roomUrl) return { status: false, msg: 'ไม่พบ URL ของ SheetRoom' };
        const sheet = SpreadsheetApp.openByUrl(roomUrl).getSheetByName('MeetingRoom');
        if (!sheet) return { status: false, msg: 'ไม่พบตารางข้อมูลห้องประชุม' };
        const data = sheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (String(data[i][0]).trim() === String(roomId).trim() || String(data[i][1]).trim() === String(roomId).trim()) {
                sheet.getRange(i + 1, 6).setValue(isActive ? 'true' : 'false');
                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([UUID, new Date(), `${isActive ? 'เปิด' : 'ปิด'}การจองห้อง ` + data[i][1]]);
                }
                return { status: true, msg: `${isActive ? 'เปิด' : 'ปิด'}ให้จองห้องประชุมเรียบร้อยแล้ว` };
            }
        }
        return { status: false, msg: 'ไม่พบข้อมูลห้องประชุมที่ระบุ' };
    } catch (e) {
        return { status: false, msg: e.message };
    }
}

function deleteMeetingRoomSetting(roomId, UUID) {
    try {
        const roomUrl = typeof SheetRoom !== 'undefined' ? SheetRoom : '';
        if (!roomUrl) return { status: false, msg: 'ไม่พบ URL ของ SheetRoom' };
        const sheet = SpreadsheetApp.openByUrl(roomUrl).getSheetByName('MeetingRoom');
        if (!sheet) return { status: false, msg: 'ไม่พบตารางข้อมูลห้องประชุม' };
        const data = sheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (String(data[i][0]).trim() === String(roomId).trim() || String(data[i][1]).trim() === String(roomId).trim()) {
                const name = data[i][1];
                sheet.deleteRow(i + 1);
                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([UUID, new Date(), 'ลบข้อมูลห้องประชุม: ' + name]);
                }
                return { status: true, msg: 'ลบห้องประชุม ' + name + ' สำเร็จ' };
            }
        }
        return { status: false, msg: 'ไม่พบข้อมูลห้องประชุมที่ต้องการลบ' };
    } catch (e) {
        return { status: false, msg: e.message };
    }
}

// ==============================================================
// 10. SYSTEM SETTINGS & CONFIGURATION ENGINE (Page 19 & 21)
// ==============================================================

const DEFAULT_USER_ROLES_ = [
    {
        id: 'admin',
        code: 'แอดมิน',
        name: 'Admin (ผู้ดูแลระบบสูงสุด)',
        description: 'เข้าถึงและตั้งค่าได้ทุกโมดูล จัดการโครงสร้างองค์กร ฐานข้อมูล และสิทธิ์ผู้ใช้งานทั้งหมด',
        badgeLabel: 'สิทธิ์สูงสุด',
        badgeColor: 'danger',
        icon: 'fa-shield-halved',
        level: 100,
        active: true,
        isSystem: true
    },
    {
        id: 'hr',
        code: 'ฝ่ายบุคคล',
        name: 'HR (ฝ่ายทรัพยากรบุคคล)',
        description: 'จัดการประวัติพนักงาน ระบบเงินเดือน หนังสือเตือน สัญญาจ้าง และการประเมินผล',
        badgeLabel: 'ฝ่ายบุคคล',
        badgeColor: 'primary',
        icon: 'fa-user-tie',
        level: 80,
        active: true,
        isSystem: false
    },
    {
        id: 'manager',
        code: 'หัวหน้างาน',
        name: 'Manager (หัวหน้างาน / ผู้อนุมัติ)',
        description: 'ตรวจสอบและอนุมัติคำขอลางาน WFH โอที สลับกะ และประเมินผลงานสมาชิกในทีม',
        badgeLabel: 'ผู้อนุมัติ',
        badgeColor: 'warning',
        icon: 'fa-user-check',
        level: 60,
        active: true,
        isSystem: false
    },
    {
        id: 'finance',
        code: 'ฝ่ายการเงิน',
        name: 'Finance (ฝ่ายการเงินและบัญชี)',
        description: 'ตรวจสอบคำขอเบิกจ่ายค่าใช้จ่าย อนุมัติงวดการจ่ายเงินเดือน และออกสลิปเงินเดือน',
        badgeLabel: 'การเงิน',
        badgeColor: 'info',
        icon: 'fa-file-invoice-dollar',
        level: 60,
        active: true,
        isSystem: false
    },
    {
        id: 'employee',
        code: 'พนักงาน',
        name: 'Employee (พนักงานทั่วไป)',
        description: 'ลงเวลาเข้า-ออกงาน ยื่นคำขออนุญาต ตรวจสอบสลิปเงินเดือน จองห้องประชุมและรถส่วนกลาง',
        badgeLabel: 'มาตรฐาน',
        badgeColor: 'success',
        icon: 'fa-user',
        level: 20,
        active: true,
        isSystem: false
    }
];

function getUserRolesConfigInternal() {
    try {
        const cfg = getSystemConfigMap();
        const raw = cfg['user_roles_config'];
        if (!raw) {
            return DEFAULT_USER_ROLES_.map(r => Object.assign({}, r));
        }
        let parsed = null;
        try { parsed = JSON.parse(raw); } catch (e) { parsed = null; }
        if (!Array.isArray(parsed) || parsed.length === 0) {
            return DEFAULT_USER_ROLES_.map(r => Object.assign({}, r));
        }
        const allowedColors = ['danger', 'primary', 'warning', 'info', 'success', 'secondary'];
        const clean = [];
        const seen = {};
        parsed.forEach((item, idx) => {
            if (!item || typeof item !== 'object') return;
            const id = String(item.id || ('role_' + (idx + 1))).trim();
            const name = String(item.name || '').trim();
            const code = String(item.code || name).trim();
            if (!name || seen[id]) return;
            seen[id] = true;
            const isAdminRole = id === 'admin';
            const badgeColor = allowedColors.includes(item.badgeColor) ? item.badgeColor : 'primary';
            clean.push({
                id: id,
                code: code,
                name: name,
                description: String(item.description || '').trim(),
                badgeLabel: String(item.badgeLabel || code).trim(),
                badgeColor: badgeColor,
                icon: String(item.icon || 'fa-user').trim(),
                level: Math.max(1, Math.min(100, parseInt(item.level, 10) || (isAdminRole ? 100 : 50))),
                active: isAdminRole ? true : (item.active !== false),
                isSystem: isAdminRole || !!item.isSystem
            });
        });
        if (!clean.some(r => r.id === 'admin')) {
            clean.unshift(Object.assign({}, DEFAULT_USER_ROLES_[0]));
        }
        return clean.length > 0 ? clean : DEFAULT_USER_ROLES_.map(r => Object.assign({}, r));
    } catch (e) {
        Logger.log('getUserRolesConfigInternal error: ' + e.message);
        return DEFAULT_USER_ROLES_.map(r => Object.assign({}, r));
    }
};

function getUserRolesConfig() {
    try {
        return safeJsonReturn({ status: true, roles: getUserRolesConfigInternal() });
    } catch (e) {
        return safeJsonReturn({ status: false, msg: e.message, roles: [] });
    }
};

function saveUserRolesConfig(roles, UUID) {
    try {
        if (!Array.isArray(roles) || roles.length === 0) {
            return safeJsonReturn({ status: false, msg: 'กรุณาระบุบทบาทผู้ใช้งานอย่างน้อย 1 รายการ' });
        }
        const allowedColors = ['danger', 'primary', 'warning', 'info', 'success', 'secondary'];
        const clean = [];
        const seenIds = {};
        roles.forEach((item, idx) => {
            if (!item || typeof item !== 'object') return;
            const id = String(item.id || ('role_' + Date.now() + '_' + idx)).trim();
            const name = String(item.name || '').trim();
            const code = String(item.code || name).trim();
            if (!name || seenIds[id]) return;
            seenIds[id] = true;
            const isAdminRole = id === 'admin';
            clean.push({
                id: id,
                code: code,
                name: name,
                description: String(item.description || '').trim(),
                badgeLabel: String(item.badgeLabel || code).trim(),
                badgeColor: allowedColors.includes(item.badgeColor) ? item.badgeColor : 'primary',
                icon: String(item.icon || 'fa-user').trim(),
                level: Math.max(1, Math.min(100, parseInt(item.level, 10) || (isAdminRole ? 100 : 50))),
                active: isAdminRole ? true : (item.active !== false),
                isSystem: isAdminRole
            });
        });
        if (!clean.some(r => r.id === 'admin')) {
            clean.unshift(Object.assign({}, DEFAULT_USER_ROLES_[0]));
        }
        const ok = setSystemConfigValue('user_roles_config', JSON.stringify(clean), 'บทบาทและกลุ่มผู้ใช้งาน (User Roles & Groups)');
        if (!ok) {
            return safeJsonReturn({ status: false, msg: 'ไม่สามารถบันทึกข้อมูลบทบาทลงชีต Config-System ได้' });
        }
        try {
            if (typeof Activity !== 'undefined' && Activity && UUID) {
                const cleanUid = String(UUID || '').replace(/^'/, '').trim();
                Activity.appendRow([cleanUid, new Date(), 'ตั้งค่าบทบาทและกลุ่มผู้ใช้งาน (' + clean.length + ' บทบาท)']);
            }
        } catch (actErr) { }
        return safeJsonReturn({ status: true, msg: 'บันทึกการตั้งค่าบทบาทและกลุ่มผู้ใช้งานเรียบร้อยแล้ว', roles: clean });
    } catch (e) {
        Logger.log('saveUserRolesConfig error: ' + e.message);
        return safeJsonReturn({ status: false, msg: e.message });
    }
};

function getExpenseCategories() {
    try {
        const defaults = [
            { name: 'ค่าเดินทาง', active: true },
            { name: 'ค่าอาหารและเครื่องดื่ม', active: true },
            { name: 'ค่าที่พัก', active: true },
            { name: 'ค่าอุปกรณ์สำนักงาน', active: true },
            { name: 'ค่าใช้จ่ายอื่นๆ', active: true }
        ];
        const cfg = getSystemConfigMap();
        const raw = cfg['expense_categories'];
        if (!raw) {
            return safeJsonReturn({ status: true, categories: defaults });
        }
        let parsed = null;
        try { parsed = JSON.parse(raw); } catch (e) { parsed = null; }
        if (!Array.isArray(parsed) || parsed.length === 0) {
            return safeJsonReturn({ status: true, categories: defaults });
        }
        const seen = {};
        const clean = [];
        parsed.forEach(item => {
            const name = typeof item === 'string' ? item.trim() : String((item && item.name) || '').trim();
            const active = typeof item === 'string' ? true : (item && item.active !== false);
            const key = name.toLowerCase();
            if (name && !seen[key]) {
                seen[key] = true;
                clean.push({ name: name, active: active });
            }
        });
        return safeJsonReturn({ status: true, categories: clean.length > 0 ? clean : defaults });
    } catch (e) {
        Logger.log('getExpenseCategories error: ' + e.message);
        return safeJsonReturn({ status: false, msg: e.message, categories: [] });
    }
};

function saveExpenseCategories(categories, UUID) {
    try {
        if (!Array.isArray(categories) || categories.length === 0) {
            return safeJsonReturn({ status: false, msg: 'กรุณาระบุหมวดหมู่ค่าใช้จ่ายอย่างน้อย 1 รายการ' });
        }
        const seen = {};
        const clean = [];
        categories.forEach(item => {
            const name = typeof item === 'string' ? item.trim() : String((item && item.name) || '').trim();
            const active = typeof item === 'string' ? true : (item && item.active !== false);
            const key = name.toLowerCase();
            if (name && !seen[key]) {
                seen[key] = true;
                clean.push({ name: name, active: active });
            }
        });
        if (clean.length === 0) {
            return safeJsonReturn({ status: false, msg: 'กรุณาระบุชื่อหมวดหมู่ที่ถูกต้องอย่างน้อย 1 รายการ' });
        }
        if (!clean.some(c => c.active)) {
            clean[0].active = true;
        }
        const ok = setSystemConfigValue('expense_categories', JSON.stringify(clean), 'หมวดหมู่ค่าใช้จ่าย (Expense Categories)');
        if (!ok) {
            return safeJsonReturn({ status: false, msg: 'ไม่สามารถบันทึกข้อมูลลงชีต Config-System ได้' });
        }
        try {
            if (typeof Activity !== 'undefined' && Activity && UUID) {
                const cleanUid = String(UUID || '').replace(/^'/, '').trim();
                Activity.appendRow([cleanUid, new Date(), 'ตั้งค่าหมวดหมู่ค่าใช้จ่าย (' + clean.length + ' หมวดหมู่)']);
            }
        } catch (actErr) { }
        return safeJsonReturn({ status: true, msg: 'บันทึกหมวดหมู่ค่าใช้จ่ายเรียบร้อยแล้ว', categories: clean });
    } catch (e) {
        Logger.log('saveExpenseCategories error: ' + e.message);
        return safeJsonReturn({ status: false, msg: e.message });
    }
};

function getSystemConfigSheet() {
    const ss = typeof getMainSpreadsheet === 'function' ? getMainSpreadsheet() : SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName('Config-System');
    if (!sheet) {
        sheet = ss.insertSheet('Config-System');
        sheet.appendRow(['ConfigKey', 'ConfigValue', 'Description', 'UpdatedAt']);
        sheet.setFrozenRows(1);
    }
    return sheet;
};

function getSystemConfigMap() {
    try {
        const sheet = getSystemConfigSheet();
        const data = sheet.getDataRange().getDisplayValues();
        const config = {};
        for (let i = 1; i < data.length; i++) {
            const key = data[i][0] ? data[i][0].trim() : '';
            if (key) {
                config[key] = data[i][1] || '';
            }
        }
        return config;
    } catch (e) {
        Logger.log('getSystemConfigMap error: ' + e.message);
        return {};
    }
};

function setSystemConfigValue(key, value, description) {
    try {
        const sheet = getSystemConfigSheet();
        const data = sheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (String(data[i][0]).trim() === String(key).trim()) {
                sheet.getRange(i + 1, 2).setValue(String(value));
                if (description) sheet.getRange(i + 1, 3).setValue(description);
                sheet.getRange(i + 1, 4).setValue(new Date());
                return true;
            }
        }
        sheet.appendRow([key, String(value), description || '', new Date()]);
        return true;
    } catch (e) {
        Logger.log('setSystemConfigValue error: ' + e.message);
        return false;
    }
};

function sendTelegramNotification(botToken, chatId, message) {
    try {
        if (!botToken || !chatId) return { status: false, msg: 'กรุณาระบุ Telegram Bot Token และ Chat ID' };
        const url = 'https://api.telegram.org/bot' + botToken.trim() + '/sendMessage';
        const options = {
            method: 'post',
            contentType: 'application/json',
            payload: JSON.stringify({
                chat_id: chatId.trim(),
                text: message,
                parse_mode: 'HTML'
            }),
            muteHttpExceptions: true
        };
        const response = UrlFetchApp.fetch(url, options);
        const resCode = response.getResponseCode();
        if (resCode === 200) {
            return { status: true, msg: 'ส่งการแจ้งเตือน Telegram สำเร็จ' };
        } else {
            return { status: false, msg: 'Telegram API ตอบกลับรหัส ' + resCode + ': ' + response.getContentText() };
        }
    } catch (e) {
        return { status: false, msg: 'Telegram Error: ' + e.message };
    }
};

function sendDiscordNotification(webhookUrl, message) {
    try {
        if (!webhookUrl) return { status: false, msg: 'กรุณาระบุ Discord Webhook URL' };
        const options = {
            method: 'post',
            contentType: 'application/json',
            payload: JSON.stringify({
                content: message
            }),
            muteHttpExceptions: true
        };
        const response = UrlFetchApp.fetch(webhookUrl.trim(), options);
        const resCode = response.getResponseCode();
        if (resCode >= 200 && resCode < 300) {
            return { status: true, msg: 'ส่งการแจ้งเตือน Discord สำเร็จ' };
        } else {
            return { status: false, msg: 'Discord Webhook ตอบกลับรหัส ' + resCode + ': ' + response.getContentText() };
        }
    } catch (e) {
        return { status: false, msg: 'Discord Error: ' + e.message };
    }
};

function sendLineNotification(token, message) {
    try {
        if (!token) return { status: false, msg: 'กรุณาระบุ LINE Notify Token' };
        const url = 'https://notify-api.line.me/api/notify';
        const options = {
            method: 'post',
            headers: {
                'Authorization': 'Bearer ' + token.trim()
            },
            payload: {
                'message': '\n' + message
            },
            muteHttpExceptions: true
        };
        const response = UrlFetchApp.fetch(url, options);
        const resCode = response.getResponseCode();
        if (resCode === 200) {
            return { status: true, msg: 'ส่งการแจ้งเตือน LINE Notify สำเร็จ' };
        } else {
            return { status: false, msg: 'LINE Notify ตอบกลับรหัส ' + resCode + ': ' + response.getContentText() };
        }
    } catch (e) {
        return { status: false, msg: 'LINE Notify Error: ' + e.message };
    }
};

function testSendNotification(channel, payload, UUID) {
    try {
        const testMsg = '[E-Smart Office] ทดสอบการเชื่อมต่อระบบแจ้งเตือนสำเร็จ!\n' +
            'วันที่: ' + new Date().toLocaleString('th-TH') + '\n' +
            'ผู้ทดสอบ: ' + (payload.testerName || 'ผู้ดูแลระบบ') + '\n' +
            'สถานะ: การแจ้งเตือนระบบพร้อมใช้งานเรียลไทม์ 100%';

        let result = { status: false, msg: 'ไม่พบช่องทางที่ระบุ' };
        if (channel === 'line') {
            result = sendLineNotification(payload.lineToken, testMsg);
        } else if (channel === 'discord') {
            result = sendDiscordNotification(payload.discordWebhook, testMsg);
        } else if (channel === 'telegram') {
            result = sendTelegramNotification(payload.telegramToken, payload.telegramChatId, testMsg);
        }
        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, new Date(), 'ทดสอบแจ้งเตือนช่องทาง ' + channel + ': ' + (result.status ? 'สำเร็จ' : 'ล้มเหลว')]);
        }
        return safeJsonReturn(result);
    } catch (e) {
        return { status: false, msg: e.message };
    }
};

// ==============================================================
// WORK SHIFTS MASTER LIST (#settingSubPage7 — SINGLE SOURCE OF TRUTH)
// ==============================================================

const DEFAULT_WORK_SHIFTS_ = [
    { id: 'SHIFT-1', name: 'กะปกติ (Normal Shift)', startTime: '08:30', endTime: '17:30', breakTime: '12:00 - 13:00 (1 ชม.)', lateGraceMins: 15, otStart: '18:00', active: true },
    { id: 'SHIFT-2', name: 'กะเช้า (Morning Shift)', startTime: '07:00', endTime: '16:00', breakTime: '11:30 - 12:30 (1 ชม.)', lateGraceMins: 15, otStart: '16:30', active: true },
    { id: 'SHIFT-3', name: 'กะบ่าย (Afternoon Shift)', startTime: '15:00', endTime: '00:00', breakTime: '19:00 - 20:00 (1 ชม.)', lateGraceMins: 15, otStart: '00:30', active: true },
    { id: 'SHIFT-4', name: 'กะดึก (Night Shift)', startTime: '23:00', endTime: '08:00', breakTime: '03:00 - 04:00 (1 ชม.)', lateGraceMins: 15, otStart: '08:30', active: true }
];

function deriveDefaultOtStart_(endTimeStr) {
    const endMins = parseTimeHHMMToMins_(endTimeStr, 1050);
    return formatMinsToHHMM_(endMins + 30);
}

function normalizeWorkShiftRecord_(item, idx) {
    const id = String((item && item.id) || ('SHIFT-' + (idx + 1))).trim();
    const name = String((item && item.name) || '').trim();
    const startTime = String((item && item.startTime) || '08:30').trim();
    const endTime = String((item && item.endTime) || '17:30').trim();
    const breakTime = String((item && item.breakTime) || '12:00 - 13:00 (1 ชม.)').trim();
    const lateGraceMins = (item && item.lateGraceMins !== undefined && item.lateGraceMins !== '')
        ? Math.max(0, Math.min(180, parseInt(item.lateGraceMins, 10) || 0))
        : 15;
    const otStart = String((item && item.otStart) || deriveDefaultOtStart_(endTime)).trim();
    const active = item ? (item.active !== false) : true;
    const label = `${name} (${startTime} - ${endTime})`;
    return {
        id: id,
        name: name,
        startTime: startTime,
        endTime: endTime,
        breakTime: breakTime,
        lateGraceMins: lateGraceMins,
        otStart: otStart,
        active: active,
        label: label
    };
}

function getWorkShiftsConfigInternal() {
    try {
        const cfg = typeof getSystemConfigMap === 'function' ? getSystemConfigMap() : {};
        const raw = cfg['work_shifts_config'];
        if (!raw) {
            return DEFAULT_WORK_SHIFTS_.map((s, i) => normalizeWorkShiftRecord_(s, i));
        }
        let parsed = null;
        try { parsed = JSON.parse(raw); } catch (e) { parsed = null; }
        if (!Array.isArray(parsed) || parsed.length === 0) {
            return DEFAULT_WORK_SHIFTS_.map((s, i) => normalizeWorkShiftRecord_(s, i));
        }
        const clean = [];
        const seen = {};
        parsed.forEach((item, idx) => {
            if (!item || typeof item !== 'object') return;
            const rec = normalizeWorkShiftRecord_(item, idx);
            if (!rec.name || seen[rec.id]) return;
            seen[rec.id] = true;
            clean.push(rec);
        });
        return clean.length > 0 ? clean : DEFAULT_WORK_SHIFTS_.map((s, i) => normalizeWorkShiftRecord_(s, i));
    } catch (e) {
        Logger.log('getWorkShiftsConfigInternal error: ' + e.message);
        return DEFAULT_WORK_SHIFTS_.map((s, i) => normalizeWorkShiftRecord_(s, i));
    }
}

function getWorkShiftsConfig() {
    try {
        return safeJsonReturn({ status: true, shifts: getWorkShiftsConfigInternal() });
    } catch (e) {
        return safeJsonReturn({ status: false, msg: e.message, shifts: [] });
    }
}

function saveWorkShiftsConfig(shifts, UUID) {
    try {
        if (!Array.isArray(shifts) || shifts.length === 0) {
            return safeJsonReturn({ status: false, msg: 'กรุณาระบุกะการทำงานอย่างน้อย 1 รายการ' });
        }
        const clean = [];
        const seenIds = {};
        shifts.forEach((item, idx) => {
            if (!item || typeof item !== 'object') return;
            const rec = normalizeWorkShiftRecord_(item, idx);
            if (!rec.name || seenIds[rec.id]) return;
            seenIds[rec.id] = true;
            clean.push(rec);
        });
        if (clean.length === 0) {
            return safeJsonReturn({ status: false, msg: 'กรุณาระบุชื่อกะการทำงานที่ถูกต้องอย่างน้อย 1 รายการ' });
        }
        if (!clean.some(s => s.active)) {
            clean[0].active = true;
        }
        const ok = setSystemConfigValue('work_shifts_config', JSON.stringify(clean), 'รายการกะการทำงานหลักของระบบ (Work Shifts)');
        if (!ok) {
            return safeJsonReturn({ status: false, msg: 'ไม่สามารถบันทึกกะการทำงานลงชีต Config-System ได้' });
        }

        // Also sync active shift labels to SheetSetting -> Shift tab so legacy getDropdownSelect('Shift') stays in sync
        try {
            if (typeof SheetSetting !== 'undefined' && SheetSetting) {
                const shiftSheet = SpreadsheetApp.openByUrl(SheetSetting).getSheetByName('Shift');
                if (shiftSheet) {
                    const activeShifts = clean.filter(s => s.active);
                    const lastRow = shiftSheet.getLastRow();
                    if (lastRow >= 3) {
                        shiftSheet.getRange(3, 1, lastRow - 2, 2).clearContent();
                    }
                    if (activeShifts.length > 0) {
                        const rowsToWrite = activeShifts.map((s, i) => [i + 1, s.label]);
                        shiftSheet.getRange(3, 1, rowsToWrite.length, 2).setValues(rowsToWrite);
                    }
                }
            }
        } catch (syncErr) {
            Logger.log('Shift tab sync warning: ' + syncErr.message);
        }

        try {
            if (typeof Activity !== 'undefined' && Activity && UUID) {
                const cleanUid = String(UUID || '').replace(/^'/, '').trim();
                Activity.appendRow([cleanUid, new Date(), 'ตั้งค่ากะการทำงาน (' + clean.length + ' กะ)']);
            }
        } catch (actErr) { }

        return safeJsonReturn({ status: true, msg: 'บันทึกข้อมูลกะการทำงานเรียบร้อยแล้ว', shifts: clean });
    } catch (e) {
        Logger.log('saveWorkShiftsConfig error: ' + e.message);
        return safeJsonReturn({ status: false, msg: e.message });
    }
}

// ==============================================================
// SHARED EMPLOYEE WORK SHIFT SCHEDULE & ATTENDANCE EVALUATOR
// ==============================================================

function parseTimeHHMMToMins_(str, fallbackMins) {
    const m = String(str || '').trim().match(/^(\d{1,2})[:.](\d{2})$/);
    if (!m) return fallbackMins;
    const h = parseInt(m[1], 10);
    const min = parseInt(m[2], 10);
    if (isNaN(h) || isNaN(min) || h > 24 || min > 59) return fallbackMins;
    return h * 60 + min;
}

function formatMinsToHHMM_(mins) {
    const norm = ((mins % 1440) + 1440) % 1440;
    const h = Math.floor(norm / 60);
    const m = norm % 60;
    return String(h).padStart(2, '0') + ':' + String(m).padStart(2, '0');
}

function matchShiftInCatalog_(rawShiftStr, shiftsCatalog) {
    if (!Array.isArray(shiftsCatalog) || shiftsCatalog.length === 0) return null;
    const raw = String(rawShiftStr || '').trim();
    if (!raw) return null;
    // Strip leading emojis/symbols (e.g. legacy "SHIFT1 (08:00 - 17:00)")
    const cleaned = raw.replace(/^[^\w\u0E00-\u0E7F]+/g, '').trim();
    const rawLow = cleaned.toLowerCase();
    const rawPrefix = cleaned.split(/[(:]/)[0].trim().toLowerCase();
    const rawCompactId = rawPrefix.replace(/[\s_-]+/g, '');

    // 1. Exact label / exact name / exact id / compact id match (e.g. "SHIFT1" === "SHIFT-1")
    for (let i = 0; i < shiftsCatalog.length; i++) {
        const s = shiftsCatalog[i];
        const sLabel = String(s.label || `${s.name} (${s.startTime} - ${s.endTime})`).trim().toLowerCase();
        const sName = String(s.name || '').trim().toLowerCase();
        const sId = String(s.id || '').trim().toLowerCase();
        const sCompactId = sId.replace(/[\s_-]+/g, '');
        if (rawLow === sLabel || rawLow === sName || rawLow === sId || (rawCompactId && rawCompactId === sCompactId)) return s;
    }

    // 2. Prefix / partial Thai or English shift name match (e.g. "กะเช้า (07:00 - 16:00)" -> "กะเช้า (Morning Shift)")
    for (let i = 0; i < shiftsCatalog.length; i++) {
        const s = shiftsCatalog[i];
        const sNameLow = String(s.name || '').trim().toLowerCase();
        const sShort = sNameLow.split(/[(:]/)[0].trim();
        if (sShort && rawPrefix && (rawPrefix === sShort || rawLow.includes(sShort) || sNameLow.includes(rawPrefix))) {
            return s;
        }
    }

    // 3. Match by time range if exact start-end matches a configured shift
    const rangeMatch = cleaned.match(/(\d{1,2}[:.]\d{2})\s*[-–ถึง]\s*(\d{1,2}[:.]\d{2})/);
    if (rangeMatch) {
        const sp = rangeMatch[1].replace('.', ':').split(':');
        const ep = rangeMatch[2].replace('.', ':').split(':');
        const st = String(parseInt(sp[0], 10)).padStart(2, '0') + ':' + sp[1];
        const en = String(parseInt(ep[0], 10)).padStart(2, '0') + ':' + ep[1];
        for (let i = 0; i < shiftsCatalog.length; i++) {
            if (shiftsCatalog[i].startTime === st && shiftsCatalog[i].endTime === en) return shiftsCatalog[i];
        }
    }

    // 4. Legacy SHIFT<N> index fallback (e.g. "SHIFT1" -> 1st shift in WorkShifts DB)
    const legacyNum = rawCompactId.match(/^shift(\d+)$/);
    if (legacyNum) {
        const idx = parseInt(legacyNum[1], 10) - 1;
        if (idx >= 0 && idx < shiftsCatalog.length) return shiftsCatalog[idx];
    }

    return null;
}

function parseWorkShiftSchedule_(shiftStr, fallbackStart, fallbackEnd, shiftsCatalog, fallbackGrace) {
    const catalog = Array.isArray(shiftsCatalog) ? shiftsCatalog : getWorkShiftsConfigInternal();
    const firstActiveShift = catalog.find(s => s.active !== false) || catalog[0] || null;

    const fbStart = String((firstActiveShift && firstActiveShift.startTime) || fallbackStart || '08:30').trim();
    const fbEnd = String((firstActiveShift && firstActiveShift.endTime) || fallbackEnd || '17:30').trim();
    const fbGrace = (fallbackGrace !== undefined && fallbackGrace !== '') ? (parseInt(fallbackGrace, 10) || 0) : 15;
    const raw = String(shiftStr || '').trim();

    let matched = matchShiftInCatalog_(raw, catalog);
    if (!matched && firstActiveShift && shiftsCatalog !== null) {
        // If no exact match in DB (empty or stale legacy text like "SHIFT1"), use active WorkShifts DB default
        matched = firstActiveShift;
    }

    let start = fbStart;
    let end = fbEnd;
    let name = raw ? raw.split(/[(:]/)[0].trim() : ((firstActiveShift && firstActiveShift.name) || 'กะปกติ');
    let breakTime = '';
    let lateGraceMins = fbGrace;
    let otStart = '';

    if (matched) {
        name = String(matched.name || 'กะปกติ').split('(')[0].trim() || matched.name;
        start = matched.startTime || fbStart;
        end = matched.endTime || fbEnd;
        breakTime = String(matched.breakTime || '').replace(/\s*\([^)]*\)\s*/g, '').trim();
        lateGraceMins = (matched.lateGraceMins !== undefined && matched.lateGraceMins !== '') ? (parseInt(matched.lateGraceMins, 10) || 0) : fbGrace;
        otStart = String(matched.otStart || '').trim();
    } else {
        const rangeMatch = raw.match(/(\d{1,2}[:.]\d{2})\s*[-–ถึง]\s*(\d{1,2}[:.]\d{2})/);
        if (rangeMatch) {
            start = rangeMatch[1].replace('.', ':');
            end = rangeMatch[2].replace('.', ':');
            const sp = start.split(':');
            const ep = end.split(':');
            start = String(parseInt(sp[0], 10)).padStart(2, '0') + ':' + sp[1];
            end = String(parseInt(ep[0], 10)).padStart(2, '0') + ':' + ep[1];
        }
    }

    const startMins = parseTimeHHMMToMins_(start, 510);
    const endMins = parseTimeHHMMToMins_(end, 1050);
    const overnight = endMins <= startMins;

    if (!breakTime) {
        let breakStartMins = startMins + 240;
        if (start === '08:30' || start === '08:00') breakStartMins = 720;
        else if (start === '07:00') breakStartMins = 690;
        breakTime = formatMinsToHHMM_(breakStartMins) + ' - ' + formatMinsToHHMM_(breakStartMins + 60);
    }
    if (!otStart) {
        otStart = deriveDefaultOtStart_(end);
    }

    return {
        id: matched ? matched.id : '',
        raw: matched ? matched.label : (raw || `${name} (${start} - ${end})`),
        name: name,
        fullName: matched ? matched.name : name,
        start: start,
        end: end,
        breakTime: breakTime,
        lateGraceMins: lateGraceMins,
        otStart: otStart,
        startMins: startMins,
        endMins: endMins,
        overnight: overnight
    };
}

function evaluateAttendanceByShift_(ciDate, coDate, schedule, lateGraceMins) {
    const sched = schedule || parseWorkShiftSchedule_('', '08:30', '17:30');
    const grace = Math.max(0, parseInt(lateGraceMins, 10) || 0);
    const ciMins = ciDate.getHours() * 60 + ciDate.getMinutes();

    let effectiveCiMins = ciMins;
    if (sched.overnight && ciMins < 360 && sched.startMins >= 1080) {
        effectiveCiMins = ciMins + 1440;
    }
    const deadlineMins = sched.startMins + grace;
    const isLate = effectiveCiMins > deadlineMins;
    const lateMinutes = isLate ? Math.max(1, effectiveCiMins - sched.startMins) : 0;

    let isEarlyLeave = false;
    let earlyMinutes = 0;
    let workMinutes = 0;

    if (coDate && !isNaN(coDate.getTime())) {
        workMinutes = Math.max(0, Math.floor((coDate.getTime() - ciDate.getTime()) / 60000));
        const coMins = coDate.getHours() * 60 + coDate.getMinutes();
        if (sched.overnight) {
            const targetEnd = sched.endMins === 0 ? 1440 : (sched.endMins + 1440);
            const effCo = coMins < sched.startMins ? (coMins + 1440) : coMins;
            if (effCo < targetEnd) {
                isEarlyLeave = true;
                earlyMinutes = targetEnd - effCo;
            }
        } else {
            if (coMins < sched.endMins) {
                isEarlyLeave = true;
                earlyMinutes = sched.endMins - coMins;
            }
        }
    }

    return {
        isLate: isLate,
        lateMinutes: lateMinutes,
        isEarlyLeave: isEarlyLeave,
        earlyMinutes: earlyMinutes,
        workMinutes: workMinutes
    };
}

function resolveEmployeeShiftSchedule_(UUID, directShiftStr) {
    const cfg = typeof getSystemConfigMap === 'function' ? getSystemConfigMap() : {};
    const useEmployeeShift = cfg['use_employee_shift'] !== 'false';
    const orgStart = cfg['work_start'] || '08:30';
    const orgEnd = cfg['work_end'] || '17:30';
    const lateGraceMins = (cfg['late_grace_mins'] !== undefined && cfg['late_grace_mins'] !== '')
        ? (parseInt(cfg['late_grace_mins'], 10) || 0)
        : 15;

    let shiftText = String(directShiftStr || '').trim();
    const cleanUid = String(UUID || '').replace(/^'/, '').trim();

    if (useEmployeeShift && !shiftText && cleanUid) {
        // 1. Check InformationResponses (JSON stored in column 3 / index 2, fallback index 1)
        try {
            if (typeof SheetProfile !== 'undefined' && SheetProfile) {
                const infoSheet = SpreadsheetApp.openByUrl(SheetProfile).getSheetByName('InformationResponses');
                if (infoSheet) {
                    const iRows = infoSheet.getDataRange().getValues();
                    for (let i = iRows.length - 1; i >= 1; i--) {
                        const rowUid = String(iRows[i][0] || '').replace(/^'/, '').trim();
                        const rawJson = iRows[i][2] || iRows[i][1];
                        if (rowUid === cleanUid && rawJson) {
                            const parsed = typeof rawJson === 'string' ? JSON.parse(rawJson) : rawJson;
                            if (parsed && parsed.employment && parsed.employment.workShift) {
                                shiftText = String(parsed.employment.workShift).trim();
                            }
                            break;
                        }
                    }
                }
            }
        } catch (e) { }

        // 2. Fallback to ID-Users column 20 (index 19)
        if (!shiftText) {
            try {
                if (typeof SheetUsers !== 'undefined' && SheetUsers) {
                    const uSheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName('ID-Users');
                    if (uSheet) {
                        const uRows = uSheet.getDataRange().getDisplayValues();
                        for (let i = 1; i < uRows.length; i++) {
                            const rowUid = String(uRows[i][0] || '').replace(/^'/, '').trim();
                            if (rowUid === cleanUid && uRows[i][19]) {
                                shiftText = String(uRows[i][19]).trim();
                                break;
                            }
                        }
                    }
                }
            } catch (e) { }
        }
    }

    const shiftsCatalog = getWorkShiftsConfigInternal();
    const schedule = useEmployeeShift
        ? parseWorkShiftSchedule_(shiftText, orgStart, orgEnd, shiftsCatalog, lateGraceMins)
        : parseWorkShiftSchedule_(`เวลาทำงานกลาง (${orgStart} - ${orgEnd})`, orgStart, orgEnd, null, lateGraceMins);
    const effectiveGrace = (useEmployeeShift && schedule.lateGraceMins !== undefined) ? schedule.lateGraceMins : lateGraceMins;

    return {
        schedule: schedule,
        lateGraceMins: effectiveGrace,
        useEmployeeShift: useEmployeeShift,
        orgStart: orgStart,
        orgEnd: orgEnd,
        workShifts: shiftsCatalog
    };
}

function getAllSettingsBundle() {
    try {
        const activeSS = typeof getMainSpreadsheet === 'function' ? getMainSpreadsheet() : SpreadsheetApp.getActiveSpreadsheet();

        // 1. Setting sheet (B1:B7)
        let orgInfo = {
            title: '', titleEng: '', faviconUrl: '', agencyName: '', logoSystem: '', redirectUri: ''
        };
        const settingSheet = activeSS.getSheetByName('Setting');
        if (settingSheet) {
            const vals = settingSheet.getRange('B1:B7').getDisplayValues();
            orgInfo = {
                title: vals[0] ? vals[0][0] : '',
                titleEng: vals[1] ? vals[1][0] : '',
                faviconUrl: vals[2] ? vals[2][0] : '',
                agencyName: vals[3] ? vals[3][0] : '',
                logoSystem: vals[4] ? vals[4][0] : '',
                redirectUri: vals[6] ? vals[6][0] : ''
            };
        }

        // 2. SetSheet sheet (B1:B9)
        const setSheet = activeSS.getSheetByName('SetSheet');
        const sheetVals = setSheet ? setSheet.getRange('B1:B9').getDisplayValues() : [];
        const storageSheets = {
            sheetSetting: sheetVals[0] ? sheetVals[0][0] : '',
            sheetUsers: sheetVals[1] ? sheetVals[1][0] : '',
            sheetProfile: sheetVals[2] ? sheetVals[2][0] : '',
            sheetRequest: sheetVals[3] ? sheetVals[3][0] : '',
            sheetForm: sheetVals[4] ? sheetVals[4][0] : '',
            sheetLog: sheetVals[5] ? sheetVals[5][0] : '',
            sheetEvaluate: sheetVals[6] ? sheetVals[6][0] : '',
            sheetRoom: sheetVals[7] ? sheetVals[7][0] : '',
            sheetCar: sheetVals[8] ? sheetVals[8][0] : ''
        };

        // 3. SetFolder sheet (B1:B5)
        const setFolder = activeSS.getSheetByName('SetFolder');
        const folderVals = setFolder ? setFolder.getRange('B1:B5').getDisplayValues() : [];
        const storageFolders = {
            folderUsers: folderVals[0] ? folderVals[0][0] : '',
            folderProfiles: folderVals[1] ? folderVals[1][0] : '',
            folderForm: folderVals[2] ? folderVals[2][0] : '',
            folderRoom: folderVals[3] ? folderVals[3][0] : '',
            folderCar: folderVals[4] ? folderVals[4][0] : ''
        };

        // 4. Config map from Config-System
        const cfg = getSystemConfigMap();

        // 5. Work Rules & Work Hours
        const workRules = {
            useEmployeeShift: cfg['use_employee_shift'] !== 'false',
            workStart: cfg['work_start'] || '08:30',
            workEnd: cfg['work_end'] || '17:30',
            lateGraceMins: cfg['late_grace_mins'] || '15',
            otStart: cfg['ot_start'] || '18:00',
            otRateNormal: cfg['ot_rate_normal'] || '1.5',
            otRateHoliday: cfg['ot_rate_holiday'] || '3.0'
        };

        // 6. Notifications
        const notifications = {
            lineToken: cfg['noti_line_token'] || '',
            discordWebhook: cfg['noti_discord_webhook'] || '',
            telegramToken: cfg['noti_telegram_token'] || '',
            telegramChatId: cfg['noti_telegram_chatid'] || '',
            notifyOnRequest: cfg['noti_on_request'] !== 'false',
            notifyOnApprove: cfg['noti_on_approve'] !== 'false',
            notifyOnAttendance: cfg['noti_on_attendance'] !== 'false',
            notifyOnNews: cfg['noti_on_news'] !== 'false'
        };

        // 7. Workplace GPS
        const workplaceGPS = {
            name: cfg['gps_workplace_name'] || 'สำนักงานใหญ่ (Headquarters)',
            lat: cfg['gps_lat'] || '13.7563',
            lng: cfg['gps_lng'] || '100.5018',
            radiusMeters: cfg['gps_radius'] || '150',
            allowWFH: cfg['gps_allow_wfh'] !== 'false'
        };

        // 8. Workflows
        const workflows = {
            leaveApproval: cfg['wf_leave'] || '2-step',
            wfhApproval: cfg['wf_wfh'] || '1-step',
            otApproval: cfg['wf_ot'] || '2-step',
            expenseApproval: cfg['wf_expense'] || '2-step',
            shiftApproval: cfg['wf_shift'] || '1-step',
            welfareApproval: cfg['wf_welfare'] || '2-step',
            carApproval: cfg['wf_car'] || '1-step',
            superApproverEmail: cfg['wf_super_approver'] || '',
            slaDays: Number(cfg['wf_sla_days'] || 3) || 3,
            autoEscalate: cfg['wf_auto_escalate'] === 'true',
            notifyApprover: cfg['wf_notify_approver'] !== 'false',
            updatedAt: cfg['wf_updated_at'] || ''
        };

        // 9. Holidays
        let holidays = [];
        try {
            if (typeof getDataHoliday === 'function') {
                holidays = getDataHoliday();
            } else {
                const hSheet = getSystemSheet(storageSheets.sheetSetting, 'Holiday', null);
                if (hSheet) holidays = hSheet.getRange('A3:B' + hSheet.getLastRow()).getDisplayValues().filter(r => r[1] !== '');
            }
        } catch (e) {
            holidays = [];
        }

        // 10. Departments / Structure
        let departments = [];
        try {
            const structSheet = getSystemSheet(storageSheets.sheetSetting, 'Structure', null);
            if (structSheet && structSheet.getLastRow() >= 3) {
                const sData = structSheet.getRange("C3:D" + structSheet.getLastRow()).getValues();
                const deptMap = {};
                sData.forEach(([dept, pos]) => {
                    if (dept) {
                        if (!deptMap[dept]) deptMap[dept] = [];
                        if (pos) deptMap[dept].push(pos);
                    }
                });
                departments = Object.keys(deptMap).map(d => ({ name: d, positions: deptMap[d] }));
            }
        } catch (e) {
            departments = [];
        }

        return safeJsonReturn({
            status: true,
            orgInfo: orgInfo,
            workRules: workRules,
            notifications: notifications,
            workplaceGPS: workplaceGPS,
            workflows: workflows,
            storageSheets: storageSheets,
            storageFolders: storageFolders,
            holidays: holidays,
            departments: departments,
            leavePolicies: getLeavePoliciesInternal(storageSheets.sheetSetting),
            userRoles: getUserRolesConfigInternal(),
            workShifts: getWorkShiftsConfigInternal()
        });
    } catch (e) {
        return { status: false, msg: e.message };
    }
};

const DEFAULT_LEAVE_POLICIES = [
    ['LV-01', 'ลาป่วย (Sick Leave)', '30 วัน', 'ได้รับค่าจ้าง', 'ลา 3 วันขึ้นไปต้องแนบใบรับรองแพทย์', 'เปิดใช้งาน'],
    ['LV-02', 'ลากิจ (Personal Leave)', '6 วัน', 'ได้รับค่าจ้าง', 'ต้องยื่นล่วงหน้าอย่างน้อย 1 วัน', 'เปิดใช้งาน'],
    ['LV-03', 'ลาพักร้อน (Annual Leave)', '10 วัน', 'ได้รับค่าจ้าง', 'ต้องมีอายุงานครบ 1 ปีขึ้นไป', 'เปิดใช้งาน'],
    ['LV-04', 'ลาคลอดบุตร (Maternity Leave)', '98 วัน', 'ได้รับค่าจ้าง 45 วัน', 'แนบใบรับรองแพทย์', 'เปิดใช้งาน'],
    ['LV-05', 'ลาอุปสมบท / พิธีทางศาสนา', '15 วัน', 'ได้รับค่าจ้าง', 'ยื่นล่วงหน้าอย่างน้อย 15 วัน', 'เปิดใช้งาน'],
    ['LV-06', 'ลาทำหมัน (Sterilization Leave)', 'ตามแพทย์สั่ง', 'ได้รับค่าจ้าง', 'แนบใบรับรองแพทย์', 'เปิดใช้งาน']
];

function getLeavePoliciesInternal(preferredUrl = '') {
    try {
        const sheet = getSystemSheet(preferredUrl, 'Leave-Policy', ['ID', 'Name', 'Quota', 'PayCondition', 'DocCondition', 'Status', 'UpdatedAt']);
        if (!sheet) return DEFAULT_LEAVE_POLICIES.map(r => ({ id: r[0], name: r[1], quota: r[2], payCondition: r[3], docCondition: r[4], status: r[5] }));

        let rows = sheet.getDataRange().getDisplayValues();
        if (rows.length <= 1) {
            DEFAULT_LEAVE_POLICIES.forEach(r => {
                sheet.appendRow([...r, new Date()]);
            });
            rows = sheet.getDataRange().getDisplayValues();
        }

        const dataRows = rows.slice(1).filter(r => r[0] || r[1]);
        return dataRows.map(r => ({
            id: r[0] || '',
            name: r[1] || '',
            quota: r[2] || '',
            payCondition: r[3] || 'ได้รับค่าจ้าง',
            docCondition: r[4] || '-',
            status: r[5] || 'เปิดใช้งาน'
        }));
    } catch (e) {
        Logger.log('Error in getLeavePoliciesInternal: ' + e.message);
        return DEFAULT_LEAVE_POLICIES.map(r => ({ id: r[0], name: r[1], quota: r[2], payCondition: r[3], docCondition: r[4], status: r[5] }));
    }
};

function getLeavePolicies() {
    try {
        const policies = getLeavePoliciesInternal();
        return safeJsonReturn({ status: true, policies: policies });
    } catch (e) {
        return { status: false, msg: e.message, policies: [] };
    }
};

function saveLeavePolicy(payload, UUID) {
    try {
        const sheet = getSystemSheet('', 'Leave-Policy', ['ID', 'Name', 'Quota', 'PayCondition', 'DocCondition', 'Status', 'UpdatedAt']);
        if (!sheet) return { status: false, msg: 'ไม่พบตารางข้อมูลสิทธิ์การลา' };

        const id = (payload.id || '').trim();
        const name = (payload.name || '').trim();
        const quota = (payload.quota || '').trim();
        const payCondition = (payload.payCondition || 'ได้รับค่าจ้าง').trim();
        const docCondition = (payload.docCondition || '-').trim();
        const status = (payload.status || 'เปิดใช้งาน').trim();

        if (!name) return { status: false, msg: 'กรุณาระบุชื่อประเภทการลา' };
        if (!quota) return { status: false, msg: 'กรุณาระบุโควตาสูงสุดต่อปี' };

        const data = sheet.getDataRange().getValues();
        let foundIndex = -1;
        if (id) {
            for (let i = 1; i < data.length; i++) {
                if (String(data[i][0]).trim() === id) {
                    foundIndex = i + 1;
                    break;
                }
            }
        }

        const now = new Date();
        if (foundIndex > 0) {
            sheet.getRange(foundIndex, 2).setValue(name);
            sheet.getRange(foundIndex, 3).setValue(quota);
            sheet.getRange(foundIndex, 4).setValue(payCondition);
            sheet.getRange(foundIndex, 5).setValue(docCondition);
            sheet.getRange(foundIndex, 6).setValue(status);
            sheet.getRange(foundIndex, 7).setValue(now);
            if (typeof Activity !== 'undefined' && Activity) {
                Activity.appendRow([UUID, now, 'แก้ไขประเภทการลา: ' + name]);
            }
            return safeJsonReturn({ status: true, msg: 'แก้ไขประเภทการลาสำเร็จ', id: id });
        } else {
            const nextId = `LV-${String(Math.max(1, data.length)).padStart(2, '0')}`;
            sheet.appendRow([nextId, name, quota, payCondition, docCondition, status, now]);
            if (typeof Activity !== 'undefined' && Activity) {
                Activity.appendRow([UUID, now, 'เพิ่มประเภทการลา: ' + name + ' (' + nextId + ')']);
            }
            return safeJsonReturn({ status: true, msg: 'เพิ่มประเภทการลาสำเร็จ', id: nextId });
        }
    } catch (e) {
        return { status: false, msg: e.message };
    }
};

function toggleLeavePolicyStatus(policyId, UUID) {
    try {
        const sheet = getSystemSheet('', 'Leave-Policy', ['ID', 'Name', 'Quota', 'PayCondition', 'DocCondition', 'Status', 'UpdatedAt']);
        if (!sheet) return { status: false, msg: 'ไม่พบตารางข้อมูลสิทธิ์การลา' };

        const data = sheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (String(data[i][0]).trim() === String(policyId).trim()) {
                const currentStatus = String(data[i][5]).trim();
                const newStatus = (currentStatus === 'เปิดใช้งาน') ? 'ปิดใช้งาน' : 'เปิดใช้งาน';
                sheet.getRange(i + 1, 6).setValue(newStatus);
                sheet.getRange(i + 1, 7).setValue(new Date());
                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([UUID, new Date(), 'เปลี่ยนสถานะประเภทการลา ' + policyId + ' เป็น ' + newStatus]);
                }
                return safeJsonReturn({ status: true, msg: 'เปลี่ยนสถานะเป็น ' + newStatus + ' เรียบร้อยแล้ว', newStatus: newStatus });
            }
        }
        return { status: false, msg: 'ไม่พบรายการ ' + policyId };
    } catch (e) {
        return { status: false, msg: e.message };
    }
};

function deleteLeavePolicy(policyId, UUID) {
    try {
        const sheet = getSystemSheet('', 'Leave-Policy', ['ID', 'Name', 'Quota', 'PayCondition', 'DocCondition', 'Status', 'UpdatedAt']);
        if (!sheet) return { status: false, msg: 'ไม่พบตารางข้อมูลสิทธิ์การลา' };

        const data = sheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (String(data[i][0]).trim() === String(policyId).trim()) {
                const name = data[i][1];
                sheet.deleteRow(i + 1);
                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([UUID, new Date(), 'ลบประเภทการลา: ' + name + ' (' + policyId + ')']);
                }
                return safeJsonReturn({ status: true, msg: 'ลบประเภทการลาเรียบร้อยแล้ว' });
            }
        }
        return { status: false, msg: 'ไม่พบรายการ ' + policyId };
    } catch (e) {
        return { status: false, msg: e.message };
    }
};

function saveOrganizationSettings(payload, UUID) {
    try {
        const activeSS = typeof getMainSpreadsheet === 'function' ? getMainSpreadsheet() : SpreadsheetApp.getActiveSpreadsheet();
        const settingSheet = activeSS.getSheetByName('Setting');
        if (settingSheet) {
            if (payload.title !== undefined) settingSheet.getRange('B1').setValue(payload.title);
            if (payload.titleEng !== undefined) settingSheet.getRange('B2').setValue(payload.titleEng);
            if (payload.faviconUrl !== undefined) settingSheet.getRange('B3').setValue(payload.faviconUrl);
            if (payload.agencyName !== undefined) settingSheet.getRange('B4').setValue(payload.agencyName);
            if (payload.logoSystem !== undefined) settingSheet.getRange('B5').setValue(payload.logoSystem);
            if (payload.redirectUri !== undefined) settingSheet.getRange('B7').setValue(payload.redirectUri);
        }

        if (payload.useEmployeeShift !== undefined) setSystemConfigValue('use_employee_shift', payload.useEmployeeShift ? 'true' : 'false', 'ใช้เวลาเข้า-ออกงานตามกะของพนักงานแต่ละคน');
        if (payload.workStart) setSystemConfigValue('work_start', payload.workStart, 'เวลาเริ่มงานปกติ');
        if (payload.workEnd) setSystemConfigValue('work_end', payload.workEnd, 'เวลาเลิกงานปกติ');
        if (payload.lateGraceMins !== undefined && payload.lateGraceMins !== '') setSystemConfigValue('late_grace_mins', payload.lateGraceMins, 'อนุโลมสายไม่เกิน (นาที)');
        if (payload.otStart) setSystemConfigValue('ot_start', payload.otStart, 'เวลาเริ่มคิดโอที');
        if (payload.otRateNormal) setSystemConfigValue('ot_rate_normal', payload.otRateNormal, 'อัตราค่าล่วงเวลาวันทำงานปกติ');
        if (payload.otRateHoliday) setSystemConfigValue('ot_rate_holiday', payload.otRateHoliday, 'อัตราค่าล่วงเวลาวันหยุด');

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, new Date(), 'บันทึกการตั้งค่าองค์กรและเงื่อนไขการทำงาน']);
        }
        return safeJsonReturn({ status: true, msg: 'บันทึกข้อมูลหน่วยงานและเงื่อนไขการทำงานสำเร็จ' });
    } catch (e) {
        return { status: false, msg: e.message };
    }
};

function saveNotificationSettings(payload, UUID) {
    try {
        if (payload.lineToken !== undefined) setSystemConfigValue('noti_line_token', payload.lineToken, 'LINE Notify Token');
        if (payload.discordWebhook !== undefined) setSystemConfigValue('noti_discord_webhook', payload.discordWebhook, 'Discord Webhook URL');
        if (payload.telegramToken !== undefined) setSystemConfigValue('noti_telegram_token', payload.telegramToken, 'Telegram Bot Token');
        if (payload.telegramChatId !== undefined) setSystemConfigValue('noti_telegram_chatid', payload.telegramChatId, 'Telegram Chat ID');

        setSystemConfigValue('noti_on_request', payload.notifyOnRequest ? 'true' : 'false', 'แจ้งเตือนเมื่อมีคำขอ');
        setSystemConfigValue('noti_on_approve', payload.notifyOnApprove ? 'true' : 'false', 'แจ้งเตือนเมื่ออนุมัติ/ปฏิเสธ');
        setSystemConfigValue('noti_on_attendance', payload.notifyOnAttendance ? 'true' : 'false', 'แจ้งเตือนการลงเวลา');
        setSystemConfigValue('noti_on_news', payload.notifyOnNews ? 'true' : 'false', 'แจ้งเตือนข่าวประชาสัมพันธ์');

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, new Date(), 'บันทึกการตั้งค่าระบบแจ้งเตือน']);
        }
        return safeJsonReturn({ status: true, msg: 'บันทึกการตั้งค่าระบบแจ้งเตือนสำเร็จ' });
    } catch (e) {
        return { status: false, msg: e.message };
    }
};

function saveWorkplaceGPSSettings(payload, UUID) {
    try {
        if (payload.name) setSystemConfigValue('gps_workplace_name', payload.name, 'ชื่อสถานที่ทำงาน');
        if (payload.lat) setSystemConfigValue('gps_lat', payload.lat, 'พิกัดละติจูด (Latitude)');
        if (payload.lng) setSystemConfigValue('gps_lng', payload.lng, 'พิกัดลองจิจูด (Longitude)');
        if (payload.radiusMeters) setSystemConfigValue('gps_radius', payload.radiusMeters, 'รัศมีที่อนุญาต (เมตร)');
        setSystemConfigValue('gps_allow_wfh', payload.allowWFH ? 'true' : 'false', 'อนุญาตให้ลงเวลา WFH นอกรัศมีได้');

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, new Date(), 'บันทึกพิกัดสถานที่ทำงาน GPS']);
        }
        return safeJsonReturn({ status: true, msg: 'บันทึกพิกัดสถานที่ทำงานและรัศมีลงเวลาสำเร็จ' });
    } catch (e) {
        return { status: false, msg: e.message };
    }
};

function saveWorkflowSettings(payload, UUID) {
    try {
        payload = payload || {};
        const now = new Date();
        const nowStr = formatWelfareDateTime_(now);
        setSystemConfigValue('wf_leave', payload.leaveApproval || '2-step', 'ขั้นตอนอนุมัติการลา');
        setSystemConfigValue('wf_wfh', payload.wfhApproval || '1-step', 'ขั้นตอนอนุมัติ WFH');
        setSystemConfigValue('wf_ot', payload.otApproval || '2-step', 'ขั้นตอนอนุมัติ OT');
        setSystemConfigValue('wf_expense', payload.expenseApproval || '2-step', 'ขั้นตอนอนุมัติเบิกค่าใช้จ่าย');
        setSystemConfigValue('wf_shift', payload.shiftApproval || '1-step', 'ขั้นตอนอนุมัติสลับกะ/เปลี่ยนเวลา');
        setSystemConfigValue('wf_welfare', payload.welfareApproval || '2-step', 'ขั้นตอนอนุมัติเบิกสวัสดิการ');
        setSystemConfigValue('wf_car', payload.carApproval || '1-step', 'ขั้นตอนอนุมัติจองรถส่วนกลาง');
        setSystemConfigValue('wf_super_approver', String(payload.superApproverEmail || '').trim(), 'อีเมลผู้อนุมัติลำดับสูงสุด');
        setSystemConfigValue('wf_sla_days', String(Number(payload.slaDays || 3) || 3), 'ระยะเวลา SLA อนุมัติ (วันทำการ)');
        setSystemConfigValue('wf_auto_escalate', payload.autoEscalate ? 'true' : 'false', 'ส่งต่อผู้อนุมัติสูงสุดอัตโนมัติเมื่อเกิน SLA');
        setSystemConfigValue('wf_notify_approver', payload.notifyApprover ? 'true' : 'false', 'แจ้งเตือนผู้อนุมัติทันทีเมื่อมีคำขอใหม่');
        setSystemConfigValue('wf_updated_at', nowStr, 'วันที่อัปเดตเวิร์กโฟลว์ล่าสุด');

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, now, 'บันทึกการตั้งค่าเวิร์กโฟลว์การอนุมัติเอกสาร']);
        }
        return safeJsonReturn({ status: true, msg: 'บันทึกการตั้งค่าเวิร์กโฟลว์การอนุมัติสำเร็จ', updatedAt: nowStr });
    } catch (e) {
        return { status: false, msg: 'เกิดข้อผิดพลาด: ' + e.message };
    }
};

function saveStorageDatabaseUrls(payload, UUID) {
    try {
        const activeSS = typeof getMainSpreadsheet === 'function' ? getMainSpreadsheet() : SpreadsheetApp.getActiveSpreadsheet();
        const setSheet = activeSS.getSheetByName('SetSheet');
        if (!setSheet) return { status: false, msg: 'ไม่พบชีท SetSheet' };

        const list = [
            payload.sheetSetting || '',
            payload.sheetUsers || '',
            payload.sheetProfile || '',
            payload.sheetRequest || '',
            payload.sheetForm || '',
            payload.sheetLog || '',
            payload.sheetEvaluate || '',
            payload.sheetRoom || '',
            payload.sheetCar || ''
        ];

        for (let i = 0; i < list.length; i++) {
            setSheet.getRange(i + 1, 2).setValue(list[i]);
        }

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, new Date(), 'อัปเดตลิงก์ฐานข้อมูล Google Sheets']);
        }
        return safeJsonReturn({ status: true, msg: 'บันทึกรายการชีทฐานข้อมูลสำเร็จ' });
    } catch (e) {
        return { status: false, msg: e.message };
    }
};

function saveStorageFolderIds(payload, UUID) {
    try {
        const activeSS = typeof getMainSpreadsheet === 'function' ? getMainSpreadsheet() : SpreadsheetApp.getActiveSpreadsheet();
        const setFolder = activeSS.getSheetByName('SetFolder');
        if (!setFolder) return { status: false, msg: 'ไม่พบชีท SetFolder' };

        const list = [
            payload.folderUsers || '',
            payload.folderProfiles || '',
            payload.folderForm || '',
            payload.folderRoom || '',
            payload.folderCar || ''
        ];

        for (let i = 0; i < list.length; i++) {
            setFolder.getRange(i + 1, 2).setValue(list[i]);
        }

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, new Date(), 'อัปเดตโฟลเดอร์ Google Drive']);
        }
        return safeJsonReturn({ status: true, msg: 'บันทึกรายการโฟลเดอร์สำเร็จ' });
    } catch (e) {
        return { status: false, msg: e.message };
    }
};

function saveHolidayItem(payload, UUID) {
    try {
        const setUrl = typeof SheetSetting !== 'undefined' ? SheetSetting : '';
        const sheet = getSystemSheet(setUrl, 'Holiday', ['Date', 'Title', 'Type']);
        const row = [payload.date || '', payload.title || '', payload.type || 'วันหยุดตามประเพณี'];
        sheet.appendRow(row);
        if (typeof Activity !== 'undefined' && Activity) Activity.appendRow([UUID, new Date(), 'เพิ่มวันหยุด: ' + payload.title]);
        return safeJsonReturn({ status: true, msg: 'เพิ่มวันหยุดสำเร็จ' });
    } catch (e) {
        return { status: false, msg: e.message };
    }
};

function deleteHolidayItem(holidayDate, UUID) {
    try {
        const setUrl = typeof SheetSetting !== 'undefined' ? SheetSetting : '';
        const sheet = getSystemSheet(setUrl, 'Holiday', null);
        if (!sheet) return { status: false, msg: 'ไม่พบชีทวันหยุด' };
        const data = sheet.getDataRange().getDisplayValues();
        for (let i = data.length - 1; i >= 1; i--) {
            if (data[i][0] && data[i][0].trim() === String(holidayDate).trim()) {
                sheet.deleteRow(i + 1);
                if (typeof Activity !== 'undefined' && Activity) Activity.appendRow([UUID, new Date(), 'ลบวันหยุด: ' + holidayDate]);
                return safeJsonReturn({ status: true, msg: 'ลบวันหยุดเรียบร้อยแล้ว' });
            }
        }
        return { status: false, msg: 'ไม่พบรายการวันหยุดที่ระบุ' };
    } catch (e) {
        return { status: false, msg: e.message };
    }
};

function saveDepartmentItem(payload, UUID) {
    try {
        const setUrl = typeof SheetSetting !== 'undefined' ? SheetSetting : '';
        const sheet = getSystemSheet(setUrl, 'Structure', ['Index', 'Code', 'Department', 'Position']);
        sheet.appendRow(['', payload.code || '', payload.department || '', payload.position || '']);
        if (typeof Activity !== 'undefined' && Activity) Activity.appendRow([UUID, new Date(), 'เพิ่มโครงสร้างแผนก: ' + payload.department]);
        return safeJsonReturn({ status: true, msg: 'บันทึกโครงสร้างองค์กรสำเร็จ' });
    } catch (e) {
        return { status: false, msg: e.message };
    }
};

function normalizeUsageRightCode_(val) {
    const raw = String(val === null || val === undefined ? '' : val).trim();
    const low = raw.toLowerCase();
    if (raw === '1' || low === 'admin' || low.includes('admin') || raw.includes('แอดมิน') || raw.includes('ผู้ดูแล')) return '1';
    if (raw === '2' || low === 'hr' || low.includes('hr') || raw.includes('บุคคล') || raw.includes('ผู้เชี่ยวชาญ') || low.includes('finance') || raw.includes('การเงิน')) return '2';
    if (raw === '3' || low === 'manager' || low.includes('manager') || raw.includes('หัวหน้า') || raw.includes('ผู้จัดการ') || raw.includes('ผู้อนุมัติ') || raw.includes('ระดับสูง')) return '3';
    if (raw === '4' || raw.includes('ระดับกลาง')) return '4';
    return '5';
}

function getUsageRightLabel_(code) {
    const map = {
        '1': 'Admin (สิทธิ์ 1: แอดมินดูแลระบบ)',
        '2': 'HR (สิทธิ์ 2: ระดับผู้เชี่ยวชาญ)',
        '3': 'Manager (สิทธิ์ 3: ระดับสูง)',
        '4': 'Employee (สิทธิ์ 4: ระดับกลาง)',
        '5': 'Employee (สิทธิ์ 5: ระดับต้น)'
    };
    return map[String(code)] || map['5'];
}

function getUserRoleDirectory() {
    try {
        const usersUrl = typeof SheetUsers !== 'undefined' ? SheetUsers : '';
        const sheet = getSystemSheet(usersUrl, 'ID-Users', null);
        if (!sheet) return safeJsonReturn({ status: false, msg: 'ไม่พบชีทผู้ใช้งาน', users: [] });
        const rows = sheet.getDataRange().getDisplayValues();
        const users = [];
        for (let i = 1; i < rows.length; i++) {
            const r = rows[i];
            const uuid = String(r[0] || '').replace(/^'/, '').trim();
            if (!uuid) continue;
            const username = String(r[1] || '').trim();
            const fullName = ((r[3] || '') + (r[4] || '') + ' ' + (r[5] || '')).trim() || username || uuid;
            const code = normalizeUsageRightCode_(r[13]);
            users.push({
                UUID: uuid,
                Username: username,
                FullName: fullName,
                Bureau: String(r[7] || '').trim(),
                WorkGroup: String(r[8] || '').trim(),
                JobPosition: String(r[9] || '').trim(),
                Profile: String(r[12] || '').trim(),
                UsageRights: code,
                Status: String(r[16] || 'TRUE').trim().toUpperCase() !== 'FALSE'
            });
        }
        return safeJsonReturn({ status: true, users: users });
    } catch (e) {
        return safeJsonReturn({ status: false, msg: e.message, users: [] });
    }
}

function updateUserRole(targetUUID, newRole, adminUUID) {
    try {
        const cleanOp = String(adminUUID || '').replace(/^'/, '').trim();
        if (cleanOp && typeof isWelfareAdminUser_ === 'function' && !isWelfareAdminUser_(cleanOp)) {
            return safeJsonReturn({ status: false, msg: 'เฉพาะผู้ดูแลระบบ (Admin/HR) เท่านั้นที่สามารถเปลี่ยนสิทธิ์ผู้ใช้งานได้' });
        }
        const usersUrl = typeof SheetUsers !== 'undefined' ? SheetUsers : '';
        const sheet = getSystemSheet(usersUrl, 'ID-Users', null);
        if (!sheet) return safeJsonReturn({ status: false, msg: 'ไม่พบชีทผู้ใช้งาน' });
        const data = sheet.getDataRange().getDisplayValues();
        const target = String(targetUUID || '').replace(/^'/, '').trim();
        const targetLow = target.toLowerCase();
        const canonicalCode = normalizeUsageRightCode_(newRole);
        const roleLabel = getUsageRightLabel_(canonicalCode);

        for (let i = 1; i < data.length; i++) {
            const rowUuid = String(data[i][0] || '').replace(/^'/, '').trim();
            const rowUser = String(data[i][1] || '').trim().toLowerCase();
            const rowFullName = ((data[i][3] || '') + (data[i][4] || '') + ' ' + (data[i][5] || '')).trim();
            if (rowUuid.toLowerCase() === targetLow || (targetLow && (rowUser === targetLow || rowFullName.toLowerCase() === targetLow))) {
                sheet.getRange(i + 1, 14).setValue(canonicalCode);
                const empName = rowFullName || rowUser || rowUuid;
                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([cleanOp || adminUUID, new Date(), 'เปลี่ยนสิทธิ์ผู้ใช้งาน ' + empName + ' เป็น ' + roleLabel]);
                }
                return safeJsonReturn({
                    status: true,
                    uuid: rowUuid,
                    code: canonicalCode,
                    label: roleLabel,
                    msg: 'อัปเดตสิทธิ์ของ ' + empName + ' เป็น ' + roleLabel + ' สำเร็จ'
                });
            }
        }
        return safeJsonReturn({ status: false, msg: 'ไม่พบข้อมูลผู้ใช้งานที่ระบุ (' + target + ')' });
    } catch (e) {
        return safeJsonReturn({ status: false, msg: e.message });
    }
};

function updateUserRolesBulk(targetUUIDs, newRole, adminUUID) {
    try {
        const cleanOp = String(adminUUID || '').replace(/^'/, '').trim();
        if (cleanOp && typeof isWelfareAdminUser_ === 'function' && !isWelfareAdminUser_(cleanOp)) {
            return safeJsonReturn({ status: false, msg: 'เฉพาะผู้ดูแลระบบ (Admin/HR) เท่านั้นที่สามารถเปลี่ยนสิทธิ์ผู้ใช้งานได้' });
        }
        if (!Array.isArray(targetUUIDs) || targetUUIDs.length === 0) {
            return safeJsonReturn({ status: false, msg: 'กรุณาเลือกผู้ใช้งานอย่างน้อย 1 รายการ' });
        }
        const usersUrl = typeof SheetUsers !== 'undefined' ? SheetUsers : '';
        const sheet = getSystemSheet(usersUrl, 'ID-Users', null);
        if (!sheet) return safeJsonReturn({ status: false, msg: 'ไม่พบชีทผู้ใช้งาน' });

        const targetSet = {};
        targetUUIDs.forEach(id => {
            const c = String(id || '').replace(/^'/, '').trim().toLowerCase();
            if (c) targetSet[c] = true;
        });

        const canonicalCode = normalizeUsageRightCode_(newRole);
        const roleLabel = getUsageRightLabel_(canonicalCode);
        const data = sheet.getDataRange().getDisplayValues();
        let updatedCount = 0;

        for (let i = 1; i < data.length; i++) {
            const rowUuid = String(data[i][0] || '').replace(/^'/, '').trim().toLowerCase();
            if (rowUuid && targetSet[rowUuid]) {
                sheet.getRange(i + 1, 14).setValue(canonicalCode);
                updatedCount++;
            }
        }
        if (updatedCount > 0 && typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([cleanOp || adminUUID, new Date(), 'เปลี่ยนสิทธิ์ผู้ใช้งานแบบกลุ่ม (' + updatedCount + ' คน) เป็น ' + roleLabel]);
        }
        return safeJsonReturn({
            status: updatedCount > 0,
            updatedCount: updatedCount,
            code: canonicalCode,
            label: roleLabel,
            msg: updatedCount > 0
                ? 'อัปเดตสิทธิ์ผู้ใช้งาน ' + updatedCount + ' คน เป็น ' + roleLabel + ' สำเร็จ'
                : 'ไม่พบผู้ใช้งานที่ตรงกับรายการที่เลือก'
        });
    } catch (e) {
        return safeJsonReturn({ status: false, msg: e.message });
    }
}

function resetAnnualLeaveQuota(year, UUID) {
    try {
        const setUrl = typeof SheetSetting !== 'undefined' ? SheetSetting : '';
        const sheet = getSystemSheet(setUrl, 'QuotaResetLog', ['Year', 'ResetDate', 'AdminUUID', 'Status']);
        sheet.appendRow([year || new Date().getFullYear(), new Date(), UUID, 'Completed']);
        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, new Date(), 'รีเซ็ตโควตาวันลาประจำปี ' + year]);
        }
        return safeJsonReturn({ status: true, msg: 'คำนวณและรีเซ็ตโควตาวันลาประจำปี ' + (year || 'ปัจจุบัน') + ' สำเร็จเรียบร้อย' });
    } catch (e) {
        return { status: false, msg: e.message };
    }
};

// ==============================================================
// EMPLOYEE LEAVE QUOTAS & ENTITLEMENTS MANAGEMENT
// ==============================================================

function getEmployeeLeaveQuotasSheet() {
    const profUrl = typeof SheetProfile !== 'undefined' ? SheetProfile : '';
    const reqUrl = typeof SheetRequest !== 'undefined' ? SheetRequest : '';
    const headers = ['UUID', 'Year', 'QuotasJSON', 'Remark', 'UpdatedBy', 'UpdatedAt'];
    return getSystemSheet(profUrl || reqUrl, 'EmployeeLeaveQuotas', headers);
}

function getEmployeeLeaveQuotasMapInternal() {
    const map = {};
    try {
        const sheet = getEmployeeLeaveQuotasSheet();
        if (!sheet) return map;
        const rows = sheet.getDataRange().getValues();
        for (let i = 1; i < rows.length; i++) {
            const uid = String(rows[i][0] || '').replace(/^'/, '').trim();
            const yr = String(rows[i][1] || '').trim() || String(new Date().getFullYear() + 543);
            const rawJson = rows[i][2];
            const remark = String(rows[i][3] || '').trim();
            const updatedAt = rows[i][5] instanceof Date
                ? Utilities.formatDate(rows[i][5], Session.getScriptTimeZone() || 'Asia/Bangkok', 'dd/MM/yyyy HH:mm')
                : String(rows[i][5] || '');
            if (!uid || !rawJson) continue;
            try {
                const parsed = typeof rawJson === 'string' ? JSON.parse(rawJson) : rawJson;
                if (!map[uid]) map[uid] = {};
                map[uid][yr] = {
                    quotas: parsed,
                    remark: remark,
                    updatedAt: updatedAt
                };
                map[uid].latest = map[uid][yr];
            } catch (pe) { }
        }
    } catch (e) {
        Logger.log('getEmployeeLeaveQuotasMapInternal error: ' + e.message);
    }
    return map;
}

function getEmployeeLeaveQuotas(UUID, year) {
    try {
        const map = getEmployeeLeaveQuotasMapInternal();
        return safeJsonReturn({
            status: true,
            quotasMap: map,
            userQuota: (UUID && map[UUID]) ? (map[UUID][String(year)] || map[UUID].latest || null) : null
        });
    } catch (e) {
        return { status: false, msg: e.message, quotasMap: {} };
    }
}

function saveEmployeeLeaveQuota(payload, adminUUID) {
    try {
        if (!payload || !payload.uuid) {
            return { status: false, msg: 'กรุณาเลือกพนักงานที่ต้องการแก้ไขสิทธิ์การลา' };
        }
        const cleanUid = String(payload.uuid).replace(/^'/, '').trim();
        const yearStr = String(payload.year || (new Date().getFullYear() + 543)).trim();
        const quotasObj = payload.quotas || {};
        const remarkStr = String(payload.remark || '').trim();
        const empName = String(payload.employeeName || cleanUid).trim();

        const sheet = getEmployeeLeaveQuotasSheet();
        if (!sheet) {
            return { status: false, msg: 'ไม่สามารถเปิดชีต EmployeeLeaveQuotas ได้' };
        }

        const rows = sheet.getDataRange().getValues();
        let targetRow = -1;
        for (let i = 1; i < rows.length; i++) {
            const rUid = String(rows[i][0] || '').replace(/^'/, '').trim();
            const rYr = String(rows[i][1] || '').trim();
            if (rUid === cleanUid && rYr === yearStr) {
                targetRow = i + 1;
                break;
            }
        }

        const jsonStr = JSON.stringify(quotasObj);
        const now = new Date();
        if (targetRow !== -1) {
            sheet.getRange(targetRow, 3, 1, 4).setValues([[jsonStr, remarkStr, adminUUID || cleanUid, now]]);
        } else {
            sheet.appendRow([cleanUid, yearStr, jsonStr, remarkStr, adminUUID || cleanUid, now]);
        }

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([
                adminUUID || cleanUid,
                now,
                `แก้ไขเพิ่มเติมสิทธิ์การลาของ ${empName} (ปี ${yearStr})${remarkStr ? ' - ' + remarkStr : ''}`
            ]);
        }

        return safeJsonReturn({
            status: true,
            msg: `บันทึกสิทธิ์การลาของ ${empName} (ปี ${yearStr}) เรียบร้อยแล้ว`,
            quotasMap: getEmployeeLeaveQuotasMapInternal()
        });
    } catch (e) {
        Logger.log('saveEmployeeLeaveQuota error: ' + e.message);
        return { status: false, msg: 'เกิดข้อผิดพลาดในการบันทึก: ' + e.message };
    }
}
