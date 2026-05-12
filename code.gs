function doGet(e) {
  // รัน Setup ทุกครั้งที่เปิดเผื่อยังไม่มี Sheet
  initialSetup();
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('ระบบจัดการห้องเรียนแบบครบวงจร')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ==========================================
// 1. ระบบฐานข้อมูลแยกชีต 100%
// ==========================================
function initialSetup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  const sheets = {
    "ตั้งค่าระบบ": ["Key", "Value"],
    "รายวิชา": ["ID", "ชื่อห้องเรียน", "รหัสวิชา", "ชื่อวิชา", "วันที่สอน (เช่น 1,2,3)"],
    "รายชื่อนักเรียน": ["ID", "ClassID", "เลขที่", "รหัสประจำตัว", "ชื่อ-สกุล"],
    "การมาเรียน": ["ID", "วันที่", "ClassID", "StudentID", "สถานะ"],
    "สั่งงาน": ["ID", "ClassID", "ชื่องาน", "คะแนนเต็ม", "กำหนดส่ง", "วันที่สร้าง"],
    "ผลการเรียน": ["ID", "StudentID", "AssignmentID", "ประเภท", "คะแนน", "วันที่", "หมายเหตุ"],
    "ข้อความ": ["ID", "StudentID", "ข้อความ", "ผู้ส่ง", "เวลา", "อ่านแล้ว"],
    "ข้อสอบ": ["ID", "ClassID", "ชื่อข้อสอบ", "เนื้อหา", "วันที่สร้าง"],
    "คำถามข้อสอบ": ["ExamID", "คำถาม", "ตัวเลือก ก", "ตัวเลือก ข", "ตัวเลือก ค", "ตัวเลือก ง", "เฉลย (0-3)"],
    "คำถามสุ่ม": ["ID", "หัวข้อ", "คำถาม", "เฉลย"] // เพิ่มคอลัมน์เฉลย
  };

  for (const [sheetName, headers] of Object.entries(sheets)) {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    }
    // อัปเดตหัวตารางเสมอเพื่อให้ตรงกับโครงสร้างใหม่
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
    sheet.setFrozenRows(1);
    
    if(sheetName === "ตั้งค่าระบบ" && sheet.getLastRow() === 1) {
        const defaultConfig = [
            ["schoolName", "โรงเรียนของฉัน"],
            ["teacherName", "ครูผู้สอน"],
            ["theme", "blue"],
            ["academicYear", "2567"]
        ];
        sheet.getRange(2, 1, defaultConfig.length, 2).setValues(defaultConfig);
    }
  }
}

// ==========================================
// 2. โหลดข้อมูลจาก Sheets กลับมาประกอบเป็น Data ให้ Frontend
// ==========================================
function getInitialData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  function formatThaiDate(val, includeTime) {
    if (!val) return '';
    let dateObj = null;
    
    if (val instanceof Date) {
      dateObj = val;
    } else {
      let str = val.toString();
      if (str.includes('GMT') || str.includes('T') || /^\d{4}-\d{2}-\d{2}/.test(str)) {
         let parsed = new Date(str);
         if (!isNaN(parsed.getTime())) dateObj = parsed;
      }
    }

    if (dateObj) {
      const day = dateObj.getDate().toString().padStart(2, '0');
      const month = (dateObj.getMonth() + 1).toString().padStart(2, '0');
      const year = (dateObj.getFullYear() + 543).toString(); 
      if (includeTime) {
        const hr = dateObj.getHours().toString().padStart(2, '0');
        const min = dateObj.getMinutes().toString().padStart(2, '0');
        return `${day}/${month}/${year} ${hr}:${min} น.`;
      }
      return `${day}/${month}/${year}`;
    }
    
    let result = val.toString();
    if(result.includes('GMT')) result = result.split(' GMT')[0]; 
    return result;
  }
  
  function readSheet(sheetName, mapRowFn) {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return [];
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];
    return data.slice(1).map(mapRowFn);
  }

  const state = {};
  
  state.config = {};
  const configSheet = ss.getSheetByName("ตั้งค่าระบบ");
  if(configSheet) {
      const configData = configSheet.getDataRange().getValues();
      for(let i=1; i<configData.length; i++) {
        state.config[configData[i][0]] = configData[i][1];
      }
  }

  state.classes = readSheet("รายวิชา", (row, i) => {
    let days = [];
    if (row[4]) days = row[4].toString().split(',').map(s => parseInt(s.trim())).filter(n => !isNaN(n));
    return {
      id: row[0] ? row[0].toString() : 'c_manual_' + i, 
      name: row[1] ? row[1].toString() : '', 
      subjectCode: row[2] ? row[2].toString() : '', 
      subjectName: row[3] ? row[3].toString() : '', 
      teachingDays: days
    };
  });

  state.students = readSheet("รายชื่อนักเรียน", (row, i) => ({
    id: row[0] ? row[0].toString() : 's_manual_' + i, 
    classId: row[1] ? row[1].toString() : '', 
    no: parseInt(row[2]) || 0, 
    code: row[3] ? row[3].toString() : '', 
    name: row[4] ? row[4].toString() : ''
  }));

  const attData = readSheet("การมาเรียน", r => r);
  const attMap = {};
  attData.forEach(r => {
      if (typeof r[3] === 'string' && r[3].startsWith('{')) {
          attMap[r[0]] = { id: r[0], date: formatThaiDate(r[1], false), classId: r[2].toString(), records: JSON.parse(r[3]) };
      } else {
          const date = formatThaiDate(r[1], false);
          const classId = r[2].toString();
          const stdId = r[3].toString();
          const status = r[4] ? r[4].toString() : 'absent';
          const key = date + "_" + classId;
          
          if (!attMap[key]) {
              attMap[key] = { id: r[0] || 'att_' + new Date().getTime(), date: date, classId: classId, records: {} };
          }
          attMap[key].records[stdId] = status;
      }
  });
  state.attendance = Object.values(attMap);

  state.assignments = readSheet("สั่งงาน", (row, i) => ({
    id: row[0] ? row[0].toString() : 'asn_manual_' + i, 
    classId: row[1] ? row[1].toString() : '', 
    title: row[2] ? row[2].toString() : '', 
    maxScore: parseInt(row[3]) || 0, 
    dueDate: formatThaiDate(row[4], false), 
    createdAt: row[5] ? row[5].toString() : ''
  }));

  state.grades = readSheet("ผลการเรียน", (row, i) => ({
    id: row[0] ? row[0].toString() : 'grd_manual_' + i, 
    studentId: row[1] ? row[1].toString() : '', 
    assignmentId: row[2] ? row[2].toString() : '', 
    type: row[3] ? row[3].toString() : '', 
    score: parseFloat(row[4]) || 0, 
    date: formatThaiDate(row[5], false),
    remark: row[6] ? row[6].toString() : '' // รับค่าหมายเหตุ
  }));

  state.messages = readSheet("ข้อความ", (row, i) => ({
    id: row[0] ? row[0].toString() : 'msg_manual_' + i, 
    studentId: row[1] ? row[1].toString() : '', 
    text: row[2] ? row[2].toString() : '', 
    sender: row[3] ? row[3].toString() : '', 
    time: formatThaiDate(row[4], true), 
    read: row[5] === true || row[5] === 'true' || row[5] === 'TRUE'
  }));

  const examData = readSheet("ข้อสอบ", r => r);
  const questionData = readSheet("คำถามข้อสอบ", r => r);
  state.exams = examData.map(r => {
      let qs = [];
      if (r.length > 4 && typeof r[4] === 'string' && r[4].startsWith('[')) {
          qs = JSON.parse(r[4]);
      } else {
          qs = questionData.filter(q => q[0] === r[0]).map(q => ({
              q: q[1].toString(), options: [q[2].toString(), q[3].toString(), q[4].toString(), q[5].toString()], ans: parseInt(q[6]) || 0
          }));
      }
      return {
          id: r[0] ? r[0].toString() : 'exam_' + new Date().getTime(),
          classId: r[1] ? r[1].toString() : '',
          title: r[2] ? r[2].toString() : '',
          content: r[3] ? r[3].toString() : '',
          createdAt: formatThaiDate(r[r.length > 5 ? 5 : 4], false),
          questions: qs
      };
  });

  state.randomQuestions = readSheet("คำถามสุ่ม", (row, i) => ({
    id: row[0] ? row[0].toString() : 'rq_manual_' + i, 
    topic: row[1] ? row[1].toString() : '', 
    question: row[2] ? row[2].toString() : '',
    answer: row[3] ? row[3].toString() : '' // รับค่าเฉลย
  }));

  return state;
}

// ==========================================
// 3. รับข้อมูลจาก Frontend มากะเทาะและเขียนลง Sheets
// ==========================================
function syncData(state) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  function writeSheet(sheetName, dataArray, mapObjFn) {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return;
    
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn() || 10;
    
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, lastCol).clearContent();
    }
    
    if (dataArray && dataArray.length > 0) {
      const rows = dataArray.map(mapObjFn);
      const cleanRows = rows.map(r => r.map(cell => cell == null ? "" : "'" + cell.toString()));
      sheet.getRange(2, 1, cleanRows.length, cleanRows[0].length).setValues(cleanRows);
    }
  }

  try {
    const configSheet = ss.getSheetByName("ตั้งค่าระบบ");
    if (configSheet && state.config) {
        const configRows = Object.keys(state.config).map(k => ["'" + k, "'" + state.config[k]]);
        if(configSheet.getLastRow() > 1) configSheet.getRange(2, 1, configSheet.getLastRow() - 1, 2).clearContent();
        if(configRows.length > 0) configSheet.getRange(2, 1, configRows.length, 2).setValues(configRows);
    }

    writeSheet("รายวิชา", state.classes, obj => [
      obj.id, obj.name, obj.subjectCode, obj.subjectName, (obj.teachingDays || []).join(", ")
    ]);

    writeSheet("รายชื่อนักเรียน", state.students, obj => [
      obj.id, obj.classId, obj.no, obj.code, obj.name
    ]);

    const attFlatData = [];
    (state.attendance || []).forEach(att => {
        for (const stdId in att.records) {
            attFlatData.push([att.id, att.date, att.classId, stdId, att.records[stdId]]);
        }
    });
    writeSheet("การมาเรียน", attFlatData, r => r);

    writeSheet("สั่งงาน", state.assignments, obj => [
      obj.id, obj.classId, obj.title, obj.maxScore, obj.dueDate, obj.createdAt
    ]);

    writeSheet("ผลการเรียน", state.grades, obj => [
      obj.id, obj.studentId, obj.assignmentId, obj.type, obj.score, obj.date, obj.remark || "" // บันทึกหมายเหตุ
    ]);

    writeSheet("ข้อความ", state.messages, obj => [
      obj.id, obj.studentId, obj.text, obj.sender, obj.time, obj.read ? "TRUE" : "FALSE"
    ]);

    const examRows = [];
    const questionRows = [];
    (state.exams || []).forEach(ex => {
        examRows.push([ex.id, ex.classId, ex.title, ex.content, ex.createdAt]);
        if(ex.questions) {
            ex.questions.forEach(q => {
                questionRows.push([ ex.id, q.q, q.options[0] || '', q.options[1] || '', q.options[2] || '', q.options[3] || '', q.ans ]);
            });
        }
    });
    writeSheet("ข้อสอบ", examRows, r => r);
    writeSheet("คำถามข้อสอบ", questionRows, r => r);

    writeSheet("คำถามสุ่ม", state.randomQuestions, obj => [
      obj.id, obj.topic, obj.question, obj.answer || ''
    ]);

    return { success: true, timestamp: new Date().getTime() };
  } catch(e) {
    return { success: false, error: e.toString() };
  }
}
