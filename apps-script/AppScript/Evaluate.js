/**
 * Evaluate Employee System - Backend Service
 * Google Apps Script backend for employee evaluations
 */

function getEvaluateSpreadsheet() {
    try {
        if (typeof SheetEvaluate !== 'undefined' && SheetEvaluate && SheetEvaluate.toString().trim() !== '') {
            return SpreadsheetApp.openByUrl(SheetEvaluate);
        }
    } catch (e) {
        Logger.log('Could not open SheetEvaluate by URL: ' + e.message);
    }
    return typeof getMainSpreadsheet === 'function' ? getMainSpreadsheet() : SpreadsheetApp.getActiveSpreadsheet();
};

function getEvaluateSheet(sheetName, defaultHeaders) {
    const ss = getEvaluateSpreadsheet();
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
        sheet = ss.insertSheet(sheetName);
        if (defaultHeaders && defaultHeaders.length > 0) {
            sheet.appendRow(defaultHeaders);
            sheet.setFrozenRows(1);
        }
    }
    return sheet;
};

// -------------------------------------------------------------
// 1. EVALUATION FORMS / TEMPLATES (แบบการประเมิน)
// -------------------------------------------------------------

function saveEvaluateForm(formData, UUID) {
    try {
        const headers = ['FormID', 'Title', 'MaxScore', 'Description', 'QuestionsJSON', 'CreatedBy', 'CreatedAt', 'Status'];
        const sheet = getEvaluateSheet('EvaluateForms', headers);
        const formId = generateUUID();
        const timestamp = new Date();

        const row = [
            formId,
            formData.title || 'แบบประเมินใหม่',
            Number(formData.maxScore) || 100,
            formData.description || '',
            JSON.stringify(formData.questions || []),
            UUID || '',
            timestamp,
            'Active'
        ];

        sheet.appendRow(row);

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, timestamp, 'สร้างแบบการประเมิน ' + formData.title]);
        }

        return {
            status: true,
            msg: 'บันทึกแบบการประเมินสำเร็จ',
            id: formId
        };
    } catch (error) {
        Logger.log('Error in saveEvaluateForm: ' + error.message);
        return {
            status: false,
            msg: 'เกิดข้อผิดพลาด: ' + error.message
        };
    }
};

function getEvaluateForms() {
    try {
        const headers = ['FormID', 'Title', 'MaxScore', 'Description', 'QuestionsJSON', 'CreatedBy', 'CreatedAt', 'Status'];
        const sheet = getEvaluateSheet('EvaluateForms', headers);
        const data = sheet.getDataRange().getValues();

        if (data.length <= 1) return [];

        const forms = [];
        for (let i = 1; i < data.length; i++) {
            const row = data[i];
            if (row[7] !== 'Deleted') {
                let questions = [];
                try {
                    questions = JSON.parse(row[4] || '[]');
                } catch (e) {
                    questions = [];
                }
                forms.push({
                    id: row[0],
                    title: row[1],
                    maxScore: row[2],
                    description: row[3],
                    questionsCount: questions.length,
                    questions: questions,
                    createdBy: row[5],
                    createdAt: row[6] instanceof Date ? formatToDateThai(row[6]) : String(row[6]),
                    status: row[7]
                });
            }
        }
        return forms;
    } catch (error) {
        Logger.log('Error in getEvaluateForms: ' + error.message);
        return [];
    }
};

function deleteEvaluateForm(formId, UUID) {
    try {
        const sheet = getEvaluateSheet('EvaluateForms');
        const data = sheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (data[i][0] === formId) {
                sheet.getRange(i + 1, 8).setValue('Deleted');
                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([UUID, new Date(), 'ลบแบบการประเมิน ' + data[i][1]]);
                }
                return { status: true, msg: 'ลบแบบการประเมินสำเร็จ' };
            }
        }
        return { status: false, msg: 'ไม่พบแบบการประเมิน' };
    } catch (error) {
        return { status: false, msg: error.message };
    }
};

// -------------------------------------------------------------
// 2. EVALUATION ROUNDS & ASSIGNMENTS (รอบการประเมิน & การมอบหมาย)
// -------------------------------------------------------------

function saveEvaluateRound(roundData, UUID) {
    try {
        const roundHeaders = ['RoundID', 'RoundName', 'FormID', 'FormTitle', 'DueDate', 'IsSelfEval', 'CreatedBy', 'CreatedAt', 'Status'];
        const assignHeaders = ['AssignmentID', 'RoundID', 'RoundName', 'FormID', 'FormTitle', 'EvaluatorUUID', 'EvaluatorName', 'EvaluateeUUID', 'EvaluateeName', 'DueDate', 'Status', 'TotalScore', 'MaxScore', 'ScorePercent', 'Grade', 'AnswersJSON', 'Comments', 'SubmittedAt'];

        const roundSheet = getEvaluateSheet('EvaluateRounds', roundHeaders);
        const assignSheet = getEvaluateSheet('EvaluateAssignments', assignHeaders);

        const roundId = generateUUID();
        const timestamp = new Date();

        roundSheet.appendRow([
            roundId,
            roundData.roundName,
            roundData.formId,
            roundData.formTitle,
            roundData.dueDate,
            roundData.isSelfEval ? 'true' : 'false',
            UUID || '',
            timestamp,
            'Active'
        ]);

        const pairings = roundData.pairings || [];
        for (let p of pairings) {
            assignSheet.appendRow([
                generateUUID(),
                roundId,
                roundData.roundName,
                roundData.formId,
                roundData.formTitle,
                p.evaluatorUUID,
                p.evaluatorName,
                p.evaluateeUUID,
                p.evaluateeName,
                roundData.dueDate,
                'รอดำเนินการ',
                '',
                roundData.maxScore || 100,
                '',
                '',
                '',
                '',
                ''
            ]);
        }

        if (typeof Activity !== 'undefined' && Activity) {
            Activity.appendRow([UUID, timestamp, 'สร้างรอบการประเมิน ' + roundData.roundName + ' (' + pairings.length + ' รายการ)']);
        }

        return {
            status: true,
            msg: 'บันทึกรอบการประเมินเรียบร้อย (' + pairings.length + ' รายการ)',
            roundId: roundId
        };
    } catch (error) {
        Logger.log('Error in saveEvaluateRound: ' + error.message);
        return {
            status: false,
            msg: 'เกิดข้อผิดพลาด: ' + error.message
        };
    }
};

function getEvaluateRounds() {
    try {
        const roundHeaders = ['RoundID', 'RoundName', 'FormID', 'FormTitle', 'DueDate', 'IsSelfEval', 'CreatedBy', 'CreatedAt', 'Status'];
        const sheet = getEvaluateSheet('EvaluateRounds', roundHeaders);
        const data = sheet.getDataRange().getValues();

        if (data.length <= 1) return [];

        const assignSheet = getEvaluateSheet('EvaluateAssignments');
        const assignData = assignSheet.getDataRange().getValues();

        const rounds = [];
        for (let i = 1; i < data.length; i++) {
            const row = data[i];
            if (row[8] !== 'Deleted') {
                const roundId = row[0];
                let countTotal = 0;
                let countDone = 0;

                for (let j = 1; j < assignData.length; j++) {
                    if (assignData[j][1] === roundId) {
                        countTotal++;
                        if (assignData[j][10] === 'ประเมินแล้ว') countDone++;
                    }
                }

                rounds.push({
                    id: roundId,
                    name: row[1],
                    formId: row[2],
                    formTitle: row[3],
                    dueDate: row[4],
                    isSelfEval: row[5] === 'true' || row[5] === true,
                    createdBy: row[6],
                    createdAt: row[7] instanceof Date ? formatToDateThai(row[7]) : String(row[7]),
                    status: row[8],
                    countTotal: countTotal,
                    countDone: countDone
                });
            }
        }
        return rounds;
    } catch (error) {
        Logger.log('Error in getEvaluateRounds: ' + error.message);
        return [];
    }
};

// -------------------------------------------------------------
// 3. USER EVALUATIONS (ตอบแบบการประเมิน & ผลการประเมิน)
// -------------------------------------------------------------

function getEvaluationsForUser(userUUID) {
    try {
        const assignHeaders = ['AssignmentID', 'RoundID', 'RoundName', 'FormID', 'FormTitle', 'EvaluatorUUID', 'EvaluatorName', 'EvaluateeUUID', 'EvaluateeName', 'DueDate', 'Status', 'TotalScore', 'MaxScore', 'ScorePercent', 'Grade', 'AnswersJSON', 'Comments', 'SubmittedAt'];
        const sheet = getEvaluateSheet('EvaluateAssignments', assignHeaders);
        const data = sheet.getDataRange().getValues();

        if (data.length <= 1) return { assignedToMe: [], evaluatedForMe: [] };

        const assignedToMe = [];
        const evaluatedForMe = [];

        for (let i = 1; i < data.length; i++) {
            const row = data[i];
            const item = {
                assignmentId: row[0],
                roundId: row[1],
                roundName: row[2],
                formId: row[3],
                formTitle: row[4],
                evaluatorUUID: row[5],
                evaluatorName: row[6],
                evaluateeUUID: row[7],
                evaluateeName: row[8],
                dueDate: row[9],
                status: row[10],
                totalScore: row[11],
                maxScore: row[12],
                scorePercent: row[13],
                grade: row[14],
                comments: row[16],
                submittedAt: row[17] instanceof Date ? formatToDateThai(row[17]) : String(row[17] || '')
            };

            // Assignments where the current user is the evaluator
            if (row[5] === userUUID) {
                assignedToMe.push(item);
            }
            // Assignments where the current user is the evaluatee
            if (row[7] === userUUID) {
                evaluatedForMe.push(item);
            }
        }

        return {
            assignedToMe: assignedToMe,
            evaluatedForMe: evaluatedForMe
        };
    } catch (error) {
        Logger.log('Error in getEvaluationsForUser: ' + error.message);
        return { assignedToMe: [], evaluatedForMe: [] };
    }
};

function getEvaluationDetail(assignmentId) {
    try {
        const assignSheet = getEvaluateSheet('EvaluateAssignments');
        const assignData = assignSheet.getDataRange().getValues();
        let targetAssignment = null;

        for (let i = 1; i < assignData.length; i++) {
            if (assignData[i][0] === assignmentId) {
                const row = assignData[i];
                let answers = {};
                try {
                    answers = JSON.parse(row[15] || '{}');
                } catch (e) {
                    answers = {};
                }
                targetAssignment = {
                    assignmentId: row[0],
                    roundId: row[1],
                    roundName: row[2],
                    formId: row[3],
                    formTitle: row[4],
                    evaluatorUUID: row[5],
                    evaluatorName: row[6],
                    evaluateeUUID: row[7],
                    evaluateeName: row[8],
                    dueDate: row[9],
                    status: row[10],
                    totalScore: row[11],
                    maxScore: row[12],
                    scorePercent: row[13],
                    grade: row[14],
                    answers: answers,
                    comments: row[16],
                    submittedAt: row[17] instanceof Date ? formatToDateThai(row[17]) : String(row[17] || '')
                };
                break;
            }
        }

        if (!targetAssignment) {
            return { status: false, msg: 'ไม่พบรายการประเมินนี้' };
        }

        // Fetch form questions
        const formSheet = getEvaluateSheet('EvaluateForms');
        const formData = formSheet.getDataRange().getValues();
        let targetForm = null;

        for (let i = 1; i < formData.length; i++) {
            if (formData[i][0] === targetAssignment.formId) {
                let questions = [];
                try {
                    questions = JSON.parse(formData[i][4] || '[]');
                } catch (e) {
                    questions = [];
                }
                targetForm = {
                    id: formData[i][0],
                    title: formData[i][1],
                    maxScore: formData[i][2],
                    description: formData[i][3],
                    questions: questions
                };
                break;
            }
        }

        return {
            status: true,
            assignment: targetAssignment,
            form: targetForm
        };
    } catch (error) {
        Logger.log('Error in getEvaluationDetail: ' + error.message);
        return { status: false, msg: error.message };
    }
};

function submitEvaluation(evalData, UUID) {
    try {
        const sheet = getEvaluateSheet('EvaluateAssignments');
        const data = sheet.getDataRange().getValues();
        const timestamp = new Date();

        for (let i = 1; i < data.length; i++) {
            if (data[i][0] === evalData.assignmentId) {
                const targetRow = i + 1;
                const totalScore = Number(evalData.totalScore) || 0;
                const maxScore = Number(evalData.maxScore) || 100;
                const scorePercent = maxScore > 0 ? ((totalScore / maxScore) * 100).toFixed(1) : '0';

                let grade = 'D';
                const pct = parseFloat(scorePercent);
                if (pct >= 85) grade = 'A';
                else if (pct >= 70) grade = 'B';
                else if (pct >= 55) grade = 'C';

                sheet.getRange(targetRow, 11).setValue('ประเมินแล้ว'); // Status
                sheet.getRange(targetRow, 12).setValue(totalScore);     // TotalScore
                sheet.getRange(targetRow, 13).setValue(maxScore);       // MaxScore
                sheet.getRange(targetRow, 14).setValue(scorePercent);   // ScorePercent
                sheet.getRange(targetRow, 15).setValue(grade);          // Grade
                sheet.getRange(targetRow, 16).setValue(JSON.stringify(evalData.answers || {})); // AnswersJSON
                sheet.getRange(targetRow, 17).setValue(evalData.comments || '');                 // Comments
                sheet.getRange(targetRow, 18).setValue(timestamp);     // SubmittedAt

                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([UUID, timestamp, 'บันทึกการประเมิน ' + data[i][8] + ' (' + totalScore + '/' + maxScore + ' คะแนน)']);
                }

                return {
                    status: true,
                    msg: 'บันทึกการประเมินเรียบร้อยแล้ว',
                    totalScore: totalScore,
                    scorePercent: scorePercent,
                    grade: grade
                };
            }
        }
        return { status: false, msg: 'ไม่พบรายการประเมินที่ระบุ' };
    } catch (error) {
        Logger.log('Error in submitEvaluation: ' + error.message);
        return { status: false, msg: error.message };
    }
};

// -------------------------------------------------------------
// 4. REPORTS, 360-DEGREE & PROBATION (Page 4, 5, 6)
// -------------------------------------------------------------

function getAnnualEvaluationSummary(roundId) {
    try {
        const sheet = getEvaluateSheet('EvaluateAssignments');
        const data = sheet.getDataRange().getValues();

        if (data.length <= 1) {
            return { total: 0, completed: 0, pending: 0, avgScore: 0, employees: [] };
        }

        let total = 0;
        let completed = 0;
        let pending = 0;
        let scoreSum = 0;

        const employeeMap = {};

        for (let i = 1; i < data.length; i++) {
            const row = data[i];
            if (!roundId || row[1] === roundId) {
                total++;
                const isDone = row[10] === 'ประเมินแล้ว';
                if (isDone) {
                    completed++;
                    const score = Number(row[13]) || 0; // ScorePercent
                    scoreSum += score;
                } else {
                    pending++;
                }

                const empUUID = row[7];
                if (!employeeMap[empUUID]) {
                    employeeMap[empUUID] = {
                        uuid: empUUID,
                        name: row[8],
                        roundName: row[2],
                        evaluationsCount: 0,
                        completedCount: 0,
                        totalScorePercentSum: 0,
                        grades: []
                    };
                }
                employeeMap[empUUID].evaluationsCount++;
                if (isDone) {
                    employeeMap[empUUID].completedCount++;
                    employeeMap[empUUID].totalScorePercentSum += Number(row[13]) || 0;
                    if (row[14]) employeeMap[empUUID].grades.push(row[14]);
                }
            }
        }

        const avgScore = completed > 0 ? (scoreSum / completed).toFixed(1) : 0;

        const employees = Object.values(employeeMap).map(e => {
            const avgPct = e.completedCount > 0 ? (e.totalScorePercentSum / e.completedCount).toFixed(1) : 0;
            let finalGrade = '-';
            if (e.completedCount > 0) {
                const p = parseFloat(avgPct);
                if (p >= 85) finalGrade = 'A';
                else if (p >= 70) finalGrade = 'B';
                else if (p >= 55) finalGrade = 'C';
                else finalGrade = 'D';
            }
            return {
                uuid: e.uuid,
                name: e.name,
                roundName: e.roundName,
                evaluationsCount: e.evaluationsCount,
                completedCount: e.completedCount,
                avgScore: avgPct,
                grade: finalGrade,
                status: e.completedCount === e.evaluationsCount ? 'เสร็จสิ้น' : 'กำลังดำเนินการ'
            };
        });

        return {
            total: total,
            completed: completed,
            pending: pending,
            avgScore: avgScore,
            completionRate: total > 0 ? ((completed / total) * 100).toFixed(1) : 0,
            employees: employees
        };
    } catch (error) {
        Logger.log('Error in getAnnualEvaluationSummary: ' + error.message);
        return { total: 0, completed: 0, pending: 0, avgScore: 0, employees: [] };
    }
};

function get360EvaluationSummary(employeeUUID) {
    try {
        const sheet = getEvaluateSheet('EvaluateAssignments');
        const data = sheet.getDataRange().getValues();

        let selfScore = null;
        const othersScores = [];

        for (let i = 1; i < data.length; i++) {
            const row = data[i];
            // Filter by evaluatee
            if (row[7] === employeeUUID && row[10] === 'ประเมินแล้ว') {
                const scorePct = parseFloat(row[13]) || 0;
                // If evaluator is same as evaluatee -> Self evaluation
                if (row[5] === row[7]) {
                    selfScore = scorePct;
                } else {
                    othersScores.push({
                        evaluatorName: row[6],
                        score: scorePct,
                        grade: row[14],
                        comments: row[16]
                    });
                }
            }
        }

        const avgOthers = othersScores.length > 0
            ? (othersScores.reduce((acc, cur) => acc + cur.score, 0) / othersScores.length).toFixed(1)
            : 0;

        const allScores = [];
        if (selfScore !== null) allScores.push(selfScore);
        othersScores.forEach(o => allScores.push(o.score));
        const overallAvg = allScores.length > 0
            ? (allScores.reduce((a, b) => a + b, 0) / allScores.length).toFixed(1)
            : 0;

        return {
            selfScore: selfScore !== null ? selfScore.toFixed(1) : '-',
            evaluatorsCount: othersScores.length,
            othersAvgScore: avgOthers,
            overallAvgScore: overallAvg,
            evaluations: othersScores
        };
    } catch (error) {
        Logger.log('Error in get360EvaluationSummary: ' + error.message);
        return { selfScore: '-', evaluatorsCount: 0, othersAvgScore: 0, overallAvgScore: 0, evaluations: [] };
    }
};

function getProbationData() {
    try {
        // 1. ดึงข้อมูลพนักงานจากฐานข้อมูลจริง ID-Users และ SheetProfile
        const userMap = new Map();
        try {
            const ssUsers = (typeof SheetUsers !== 'undefined' && SheetUsers) ? SpreadsheetApp.openByUrl(SheetUsers) : null;
            if (ssUsers) {
                const uSheet = ssUsers.getSheetByName("ID-Users");
                if (uSheet) {
                    const uData = uSheet.getDataRange().getDisplayValues();
                    for (let i = 1; i < uData.length; i++) {
                        const r = uData[i];
                        const uid = String(r[0] || '').replace(/^'/, '').trim();
                        if (!uid) continue;
                        userMap.set(uid, {
                            uuid: uid,
                            empCode: String(r[1] || '').trim(),
                            name: `${r[3] || ''}${r[4] || ''} ${r[5] || ''}`.trim() || r[1],
                            prefix: r[3] || '',
                            firstName: r[4] || '',
                            surname: r[5] || '',
                            department: r[7] || r[8] || 'ฝ่ายงาน',
                            bureau: r[7] || '',
                            workGroup: r[8] || '',
                            position: r[9] || 'พนักงาน',
                            employmentStatus: String(r[15] || '').trim(),
                            isActive: String(r[16] || '').toUpperCase() !== 'FALSE',
                            startDate: String(r[18] || '').trim()
                        });
                    }
                }
            }
        } catch (ue) {
            Logger.log('Error reading ID-Users in getProbationData: ' + ue.message);
        }

        // ดึงข้อมูลเพิ่มเติมจาก SheetProfile -> InformationResponses (ถ้ามี)
        try {
            const ssProfile = (typeof SheetProfile !== 'undefined' && SheetProfile) ? SpreadsheetApp.openByUrl(SheetProfile) : null;
            if (ssProfile) {
                const infoSheet = ssProfile.getSheetByName("InformationResponses");
                if (infoSheet) {
                    const infoRows = infoSheet.getDataRange().getValues();
                    for (let i = 1; i < infoRows.length; i++) {
                        const uid = String(infoRows[i][0] || '').replace(/^'/, '').trim();
                        const rawJson = infoRows[i][2];
                        if (uid && rawJson && userMap.has(uid)) {
                            try {
                                const parsed = typeof rawJson === 'string' ? JSON.parse(rawJson) : rawJson;
                                const user = userMap.get(uid);
                                if (parsed.information) {
                                    if (parsed.information.department) user.department = parsed.information.department;
                                    if (parsed.information.position) user.position = parsed.information.position;
                                }
                                if (parsed.employment && parsed.employment.employmentStatus) {
                                    user.employmentStatus = parsed.employment.employmentStatus;
                                }
                                if (parsed.dateEmployment && parsed.dateEmployment.startDate) {
                                    user.startDate = parsed.dateEmployment.startDate;
                                }
                            } catch (pe) { }
                        }
                    }
                }
            }
        } catch (pe) {
            Logger.log('Error reading SheetProfile in getProbationData: ' + pe.message);
        }

        // 2. เปิดตาราง EvaluateProbation
        const probationHeaders = ['ProbationID', 'EmployeeUUID', 'EmployeeName', 'Department', 'Position', 'StartDate', 'ProbationDays', 'Stage', 'Notes', 'UpdatedAt'];
        const sheet = getEvaluateSheet('EvaluateProbation', probationHeaders);
        const data = sheet.getDataRange().getValues();

        let probationers = [];
        const existingUuids = new Set();

        if (data.length > 1) {
            for (let i = 1; i < data.length; i++) {
                const row = data[i];
                const pId = row[0];
                const uid = String(row[1] || '').trim();
                existingUuids.add(uid);

                const dbUser = userMap.get(uid);
                const realName = dbUser ? dbUser.name : (row[2] || '-');
                const realDept = dbUser ? dbUser.department : (row[3] || '-');
                const realPos = dbUser ? dbUser.position : (row[4] || '-');

                // ใช้วันเริ่มงานจริงจากฐานข้อมูล ถ้าไม่มีใช้ค่าในตาราง probation
                let rawStartDate = (dbUser && dbUser.startDate) ? dbUser.startDate : row[5];
                if (!rawStartDate || rawStartDate === '-') rawStartDate = row[5];
                const formattedStartDate = formatThaiDateOnly(rawStartDate);

                const stage = row[7] || 'พนักงานทดลองงาน';
                const probationDays = row[6] || 90;
                const notes = row[8] || '';
                const updatedAt = row[9] instanceof Date ? formatThaiDateOnly(row[9]) : String(row[9] || '');

                // อัปเดตข้อมูลและแก้ไขวันที่ 3112 ใน Google Sheets ให้สะอาดถูกต้อง
                if (dbUser && (row[2] !== realName || row[3] !== realDept || row[4] !== realPos || String(row[5]).includes('3112') || (row[5] instanceof Date))) {
                    try {
                        sheet.getRange(i + 1, 3).setValue(realName);
                        sheet.getRange(i + 1, 4).setValue(realDept);
                        sheet.getRange(i + 1, 5).setValue(realPos);
                        sheet.getRange(i + 1, 6).setValue("'" + (formattedStartDate !== '-' ? formattedStartDate : (dbUser.startDate || '01/10/2569')));
                    } catch (we) { }
                }

                probationers.push({
                    id: pId,
                    uuid: uid,
                    name: realName,
                    department: realDept,
                    position: realPos,
                    startDate: formattedStartDate,
                    probationDays: probationDays,
                    stage: stage,
                    notes: notes,
                    updatedAt: updatedAt
                });
            }
        }

        // 3. ซิงค์พนักงานจากฐานข้อมูลที่ระบุสถานะเป็น "พนักงานทดลองงาน" หรือ "ทดลองงาน" เข้าระบบอัตโนมัติ
        const probationKeywords = ['ทดลองงาน', 'พนักงานทดลองงาน', 'probation'];
        userMap.forEach((u) => {
            const isProbationUser = probationKeywords.some(kw => (u.employmentStatus || '').toLowerCase().includes(kw));
            if (isProbationUser && !existingUuids.has(u.uuid)) {
                const newPId = generateUUID();
                const now = new Date();
                const startStr = u.startDate || formatThaiDateOnly(now);
                const defaultStage = 'พนักงานทดลองงาน';
                sheet.appendRow([newPId, u.uuid, u.name, u.department, u.position, "'" + startStr, 90, defaultStage, 'รอประเมินผล', now]);
                existingUuids.add(u.uuid);
                probationers.push({
                    id: newPId,
                    uuid: u.uuid,
                    name: u.name,
                    department: u.department,
                    position: u.position,
                    startDate: formatThaiDateOnly(startStr),
                    probationDays: 90,
                    stage: defaultStage,
                    notes: 'รอประเมินผล',
                    updatedAt: formatThaiDateOnly(now)
                });
            }
        });

        // หากยังไม่มีข้อมูลในชีต ให้ดึงจากพนักงานที่กำลังทำงานอยู่ (Active Users) พร้อมวันเริ่มงานจริง
        if (probationers.length === 0 && userMap.size > 0) {
            const activeUsers = Array.from(userMap.values()).filter(u => u.isActive).slice(0, 5);
            const stages = ['พนักงานทดลองงาน', 'กำลังถูกประเมิน', 'กำลังตัดสินใจ', 'รอฝ่ายบุคคลอนุมัติ'];
            activeUsers.forEach((u, idx) => {
                const newPId = generateUUID();
                const now = new Date();
                const stage = stages[idx % stages.length];
                const startStr = u.startDate || '01/10/2569';
                sheet.appendRow([newPId, u.uuid, u.name, u.department, u.position, "'" + startStr, 90, stage, 'รอติดตามผล', now]);
                probationers.push({
                    id: newPId,
                    uuid: u.uuid,
                    name: u.name,
                    department: u.department,
                    position: u.position,
                    startDate: formatThaiDateOnly(startStr),
                    probationDays: 90,
                    stage: stage,
                    notes: 'รอติดตามผล',
                    updatedAt: formatThaiDateOnly(now)
                });
            });
        }

        // นับจำนวนพนักงานในแต่ละขั้นตอน
        const counts = {
            stage1: probationers.filter(p => p.stage === 'พนักงานทดลองงาน').length,
            stage2: probationers.filter(p => p.stage === 'กำลังถูกประเมิน').length,
            stage3: probationers.filter(p => p.stage === 'กำลังตัดสินใจ').length,
            stage4: probationers.filter(p => p.stage === 'รอฝ่ายบุคคลอนุมัติ').length,
        };

        return {
            counts: counts,
            probationers: probationers
        };
    } catch (error) {
        Logger.log('Error in getProbationData: ' + error.message);
        return { counts: { stage1: 0, stage2: 0, stage3: 0, stage4: 0 }, probationers: [] };
    }
}

function updateProbationStage(probationId, newStage, UUID) {
    try {
        const sheet = getEvaluateSheet('EvaluateProbation');
        const data = sheet.getDataRange().getValues();
        const timestamp = new Date();

        for (let i = 1; i < data.length; i++) {
            if (data[i][0] === probationId) {
                sheet.getRange(i + 1, 8).setValue(newStage);
                sheet.getRange(i + 1, 10).setValue(timestamp);

                if (typeof Activity !== 'undefined' && Activity) {
                    Activity.appendRow([UUID, timestamp, 'อัปเดตสถานะทดลองงาน ' + data[i][2] + ' เป็น ' + newStage]);
                }
                return { status: true, msg: 'อัปเดตสถานะสำเร็จเป็น: ' + newStage };
            }
        }
        return { status: false, msg: 'ไม่พบข้อมูลพนักงานทดลองงาน' };
    } catch (error) {
        return { status: false, msg: error.message };
    }
};
