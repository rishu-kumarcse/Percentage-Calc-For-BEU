const fs = require('fs');
const os = require('os');
const path = require('path');
const express = require('express');
const XLSX = require('xlsx');

const app = express();
const PORT = Number(process.env.PORT) || 3000;
const DATA_DIR = path.join(__dirname, 'data');

const ROMAN_TO_NUM = {
  I: 1,
  II: 2,
  III: 3,
  IV: 4,
  V: 5,
  VI: 6,
  VII: 7,
  VIII: 8,
};

const GRADE_BANDS = {
  'A+': [89.5, 100.1],
  A: [79.5, 89.99],
  B: [69.5, 79.99],
  C: [59.5, 69.99],
  D: [49.5, 59.99],
  P: [39.5, 49.99],
  F: [0, 39.99],
};

function matchesGrade(score, max, rawGrade) {
  if (!Number.isFinite(score) || !max || !rawGrade) return false;
  const g = String(rawGrade).replace(/\*/g, '').trim().toUpperCase();
  const band = GRADE_BANDS[g];
  if (!band) return false;
  const pct = (score / max) * 100;
  return pct >= band[0] && pct <= band[1];
}

function parseNum(val) {
  if (val === undefined || val === null) return null;
  const clean = String(val).replace(/[\\*^]/g, '').trim();
  if (!clean || ['AB', 'NA', 'N/A', 'NE', 'CA', 'UMC', '-'].includes(clean.toUpperCase())) {
    return null;
  }
  const n = Number(clean);
  return Number.isFinite(n) && n >= 0 ? n : null;
}

function parseSemesterNumber(raw, fallbackFileName = '') {
  if (raw !== undefined && raw !== null && String(raw).trim() !== '') {
    const s = String(raw).trim().toUpperCase();
    const romanMatch = s.match(/(?:SEMESTER\s*[:\-]?\s*)?\b(VIII|VII|VI|IV|V|III|II|I)\b/);
    if (romanMatch && ROMAN_TO_NUM[romanMatch[1]]) return ROMAN_TO_NUM[romanMatch[1]];
    const digitMatch = s.match(/\b([1-8])(?:ST|ND|RD|TH)?\b/);
    if (digitMatch) return Number(digitMatch[1]);
  }
  if (fallbackFileName) {
    const fnMatch = fallbackFileName.match(/(?:^|[^0-9])([1-8])(?:st|nd|rd|th)?[_\s-]*sem/i)
      || fallbackFileName.match(/sem[_\s-]*([1-8])(?:[^0-9]|$)/i);
    if (fnMatch) return Number(fnMatch[1]);
  }
  return null;
}

function inferMaxMarks(isPractical, ese, ia, total, grade, subjectName = '') {
  if (/nptel/i.test(subjectName)) return 100;
  if (/\bseminar\b/i.test(subjectName)
    && (total === null || total <= 50)
    && (ese === null || ese <= 35)
    && (ia === null || ia <= 20)) {
    return 50;
  }
  if (total === null) return isPractical ? 50 : 100;
  if (!isPractical) {
    return total > 100 ? Math.ceil(total / 50) * 50 : 100;
  }
  if (total > 50 || (ese !== null && ese > 35) || (ia !== null && ia > 20)) {
    return 100;
  }
  const m50 = matchesGrade(total, 50, grade);
  const m100 = matchesGrade(total, 100, grade);
  if (m50 && !m100) return 50;
  if (m100 && !m50) return 100;
  return 50;
}

/**
 * Standard RFC-4180 CSV parser (handles quoted JSON fields & UTF-8 BOM).
 */
function parseCsvText(raw) {
  const text = raw.replace(/^\uFEFF/, '');
  const rows = [];
  let row = [];
  let cell = '';
  let inQuotes = false;

  for (let i = 0; i < text.length; i += 1) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          cell += '"';
          i += 1;
        } else {
          inQuotes = false;
        }
      } else {
        cell += ch;
      }
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === ',') {
      row.push(cell);
      cell = '';
    } else if (ch === '\r') {
      if (text[i + 1] === '\n') i += 1;
      row.push(cell);
      cell = '';
      rows.push(row);
      row = [];
    } else if (ch === '\n') {
      row.push(cell);
      cell = '';
      rows.push(row);
      row = [];
    } else {
      cell += ch;
    }
  }
  if (cell.length > 0 || row.length > 0) {
    row.push(cell);
    rows.push(row);
  }
  return rows;
}

function rowToObject(headers, values) {
  const obj = {};
  headers.forEach((h, idx) => {
    obj[String(h || '').replace(/^\uFEFF/, '').trim().toLowerCase()] = values[idx] ?? '';
  });
  return obj;
}

/**
 * Parses a row from BEU portal exports containing `tables_json` (such as BEU_6th_Semester_Results.csv).
 * Uses the authoritative Registration No. inside `tables_json` rather than an outer column that may be shifted.
 */
function parseBeuTablesRow(obj, fileName) {
  const status = String(obj.status || '').toLowerCase();
  if (status && !status.includes('captured') && !obj.tables_json) return null;
  if (!obj.tables_json) return null;

  let tables;
  try {
    tables = JSON.parse(obj.tables_json);
  } catch {
    return null;
  }
  if (!Array.isArray(tables) || tables.length < 2) return null;

  let regNo = '';
  let semester = null;
  let exam = '';
  let studentName = String(obj.student_name || '').trim();
  let collegeName = String(obj.college_name || '').trim();
  let courseName = String(obj.course_name || '').trim();
  let remarks = String(obj.remarks || '').replace(/\bNote\b/i, '').trim();
  let sgpa = null;
  let cgpa = null;
  const subjects = [];

  for (const table of tables) {
    if (!Array.isArray(table) || table.length === 0) continue;
    const headerRow = table[0].map((c) => String(c || '').trim().toLowerCase());

    // Metadata table
    if (headerRow.some((c) => c.startsWith('semester:'))) {
      for (const tr of table) {
        const c0 = String(tr[0] || '').trim();
        const c1 = String(tr[1] || '').trim();
        if (/^semester:/i.test(c0)) {
          semester = parseSemesterNumber(c0, fileName);
        }
        if (/examination/i.test(c1)) {
          exam = c1.replace(/^examination[^:]*:\s*/i, '').trim();
        }
        if (/^registration\s*no/i.test(c0) && c1) {
          regNo = c1.replace(/[^0-9]/g, '');
        }
        if (/^student\s*name/i.test(c0) && c1) studentName = c1;
        if (/^college\s*name/i.test(c0) && c1) collegeName = c1;
        if (/^course\s*name/i.test(c0) && c1) courseName = c1;
      }
      continue;
    }

    // Subject marks table (Theory or Practical)
    if (headerRow.includes('subject code') && headerRow.includes('total')) {
      const codeIdx = headerRow.indexOf('subject code');
      const nameIdx = headerRow.indexOf('subject name');
      const eseIdx = headerRow.indexOf('ese');
      const iaIdx = headerRow.indexOf('ia');
      const totalIdx = headerRow.indexOf('total');
      const gradeIdx = headerRow.indexOf('grade');
      const creditIdx = headerRow.indexOf('credit');

      for (let i = 1; i < table.length; i += 1) {
        const tr = table[i];
        const code = String(tr[codeIdx] || '').trim().toUpperCase();
        if (!code) continue;
        const name = String(tr[nameIdx] || '').trim();
        const ese = eseIdx >= 0 ? parseNum(tr[eseIdx]) : null;
        const ia = iaIdx >= 0 ? parseNum(tr[iaIdx]) : null;
        let obtained = parseNum(tr[totalIdx]);
        if (obtained === null && ese !== null && ia !== null) obtained = ese + ia;
        const grade = gradeIdx >= 0 ? String(tr[gradeIdx] || '').trim().toUpperCase() : '';
        const credit = creditIdx >= 0 ? parseNum(tr[creditIdx]) : null;
        const isPractical = code.endsWith('P') || /lab/i.test(name);
        const maximum = inferMaxMarks(isPractical, ese, ia, obtained, grade, name);

        subjects.push({
          code,
          name,
          type: isPractical ? 'Practical' : 'Theory',
          ese,
          ia,
          obtained: obtained ?? 0,
          maximum,
          grade,
          credit,
        });
      }
      continue;
    }

    // SGPA / CGPA table
    if (headerRow[0] === 'semester' && headerRow.includes('cur. cgpa')) {
      const sgpaRow = table.find((tr) => String(tr[0] || '').trim().toUpperCase() === 'SGPA');
      if (sgpaRow) {
        const semLabels = table[0].map((c) => String(c || '').trim().toUpperCase());
        const cgpaIdx = semLabels.indexOf('CUR. CGPA');
        if (cgpaIdx >= 0) cgpa = parseNum(sgpaRow[cgpaIdx]);
        if (semester) {
          const romanKey = Object.keys(ROMAN_TO_NUM).find((k) => ROMAN_TO_NUM[k] === semester);
          const semIdx = semLabels.indexOf(romanKey);
          if (semIdx >= 0) sgpa = parseNum(sgpaRow[semIdx]);
        }
      }
    }
  }

  // Fallback to outer column only if tables_json didn't have a registration number
  if (!regNo) regNo = String(obj.registration_number || '').replace(/[^0-9]/g, '');
  if (!semester) semester = parseSemesterNumber('', fileName);
  if (!regNo || !semester || subjects.length === 0) return null;

  const totalObtained = Number(subjects.reduce((s, x) => s + x.obtained, 0).toFixed(2));
  const totalMaximum = Number(subjects.reduce((s, x) => s + x.maximum, 0).toFixed(2));
  const percentage = totalMaximum > 0 ? Number(((totalObtained / totalMaximum) * 100).toFixed(2)) : 0;

  return {
    registrationNumber: regNo,
    semester,
    exam,
    studentName,
    collegeName,
    courseName,
    remarks,
    sgpa,
    cgpa,
    subjects,
    totalObtained,
    totalMaximum,
    percentage,
    sourceFile: fileName,
  };
}

function pickField(obj, keys) {
  for (const k of keys) {
    if (obj[k] !== undefined && obj[k] !== null && String(obj[k]).trim() !== '') {
      return String(obj[k]).trim();
    }
  }
  return '';
}

/**
 * Parses a standard Excel/CSV row (e.g., reg_no, semester, obtained_marks, max_marks).
 */
function parseGenericRow(obj, fileName) {
  const regNo = pickField(obj, [
    'registration_number',
    'registration no',
    'registration no.',
    'reg_no',
    'reg no',
    'regno',
    'roll_no',
    'roll',
  ]).replace(/[^0-9A-Za-z]/g, '');
  if (!regNo) return null;

  const semRaw = pickField(obj, ['semester', 'sem', 'semester_no']);
  const semester = parseSemesterNumber(semRaw, fileName);
  if (!semester) return null;

  const obtained = parseNum(
    pickField(obj, [
      'obtained_marks',
      'total_obtained',
      'marks_obtained',
      'obtained',
      'total',
      'marks',
    ])
  );
  const maximum = parseNum(
    pickField(obj, [
      'max_marks',
      'total_maximum',
      'maximum_marks',
      'maximum',
      'max',
      'total_marks',
      'out_of',
    ])
  );
  const explicitPct = parseNum(pickField(obj, ['percentage', 'percent', 'pct']));

  if (obtained === null && explicitPct === null) return null;

  const finalMax = maximum && maximum > 0 ? maximum : null;
  const percentage =
    obtained !== null && finalMax !== null
      ? Number(((obtained / finalMax) * 100).toFixed(2))
      : explicitPct !== null
        ? Number(explicitPct.toFixed(2))
        : 0;

  return {
    registrationNumber: regNo,
    semester,
    exam: pickField(obj, ['exam', 'examination']),
    studentName: pickField(obj, ['student_name', 'name']),
    collegeName: pickField(obj, ['college_name', 'college']),
    courseName: pickField(obj, ['course_name', 'course', 'branch']),
    remarks: pickField(obj, ['remarks', 'remark', 'result', 'status']),
    sgpa: parseNum(pickField(obj, ['sgpa'])),
    cgpa: parseNum(pickField(obj, ['cgpa'])),
    subjects: [],
    totalObtained: obtained,
    totalMaximum: finalMax,
    percentage,
    sourceFile: fileName,
  };
}

/**
 * Parses a multi-sheet BEU Excel workbook with `Results`, `Subject Marks`, and/or `Portal Tables` sheets.
 * Uses `Portal Tables` (Table 4) for the true current-semester SGPA and Cur. CGPA when present,
 * because the `Results` sheet's SGPA column can contain Semester I's SGPA in some portal exports.
 */
function parseBeuWorkbook(wb, fileName) {
  const sheetNames = wb.SheetNames || [];
  const resultsSheetName = sheetNames.includes('Master Results')
    ? 'Master Results'
    : sheetNames.includes('Results')
      ? 'Results'
      : null;
  const hasSubjectMarks = sheetNames.includes('Subject Marks');
  const hasPortalTables = sheetNames.includes('Portal Tables');
  const hasUniversityRanks = sheetNames.includes('University Ranks');

  if (!resultsSheetName && !hasSubjectMarks && !hasPortalTables) {
    return null; // Not a BEU multi-sheet workbook; let generic parser handle it
  }

  const resultsMap = new Map(); // regNo -> record skeleton

  // 1. Parse `Master Results` or `Results` sheet
  if (resultsSheetName) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[resultsSheetName], { defval: '' });
    for (const raw of rows) {
      const regNo = String(raw['Registration No'] || raw['Requested Registration No'] || '')
        .trim()
        .replace(/[^0-9A-Za-z]/g, '');
      if (!regNo) continue;

      const status = String(raw['Status'] || '').toLowerCase();
      if (status && status.includes('not found')) continue;

      const semester = parseSemesterNumber(raw['Semester'], fileName) || 6;
      resultsMap.set(regNo, {
        registrationNumber: regNo,
        semester,
        exam: '',
        studentName: String(raw['Student Name'] || '').trim(),
        collegeName: String(raw['College'] || raw['College Name'] || '').trim(),
        courseName: String(raw['Course'] || raw['Course Name'] || '').trim(),
        remarks: String(raw['Remarks'] || '').trim(),
        sgpa: parseNum(raw['SGPA']),
        cgpa: parseNum(raw['CGPA']),
        capturedAt: String(raw['Captured At'] || '').trim(),
        subjects: [],
        totalObtained: 0,
        totalMaximum: 0,
        percentage: 0,
        sourceFile: fileName,
      });
    }
  }

  // 2. Parse `Subject Marks` sheet (richer subject names)
  const subjectsByReg = new Map();
  if (hasSubjectMarks) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets['Subject Marks'], { defval: '' });
    for (const raw of rows) {
      const regNo = String(raw['Registration No'] || '').trim().replace(/[^0-9A-Za-z]/g, '');
      const code = String(raw['Subject Code'] || '').trim().toUpperCase();
      if (!regNo || !code) continue;

      const name = String(raw['Subject Name'] || code).trim();
      const ese = parseNum(raw['ESE']);
      const ia = parseNum(raw['IA']);
      let obtained = parseNum(raw['Total']);
      if (obtained === null && ese !== null && ia !== null) obtained = ese + ia;
      const grade = String(raw['Grade'] || '').replace(/\\/g, '').trim().toUpperCase();
      const credit = parseNum(raw['Credit']);
      const category = String(raw['category'] || raw['Category'] || '').trim().toLowerCase();
      const isPractical = category.includes('pract') || code.endsWith('P') || /\blab\b/i.test(name);
      const maximum = inferMaxMarks(isPractical, ese, ia, obtained, grade, name);

      if (!subjectsByReg.has(regNo)) subjectsByReg.set(regNo, []);
      subjectsByReg.get(regNo).push({
        code,
        name,
        type: isPractical ? 'Practical' : 'Theory',
        ese,
        ia,
        obtained: obtained ?? 0,
        maximum,
        grade,
        credit,
      });

      if (!resultsMap.has(regNo)) {
        resultsMap.set(regNo, {
          registrationNumber: regNo,
          semester: parseSemesterNumber('', fileName) || 6,
          exam: '',
          studentName: String(raw['Student Name'] || '').trim(),
          collegeName: '',
          courseName: '',
          remarks: '',
          sgpa: null,
          cgpa: null,
          subjects: [],
          totalObtained: 0,
          totalMaximum: 0,
          percentage: 0,
          sourceFile: fileName,
        });
      }
    }
  }

  // 3. Parse `Portal Tables` sheet for authoritative SGPA (current semester) & Cur. CGPA (and metadata fallback)
  if (hasPortalTables) {
    const matrix = XLSX.utils.sheet_to_json(wb.Sheets['Portal Tables'], { header: 1, defval: '' });
    const tableHeaders = new Map(); // `${regNo}::${tableNum}` -> header cells

    for (let i = 1; i < matrix.length; i += 1) {
      const row = matrix[i];
      if (!row || row.length < 5) continue;
      const regNo = String(row[0] || '').trim().replace(/[^0-9A-Za-z]/g, '');
      const studentName = String(row[1] || '').trim();
      const tableNum = Number(row[2]);
      const rowNum = Number(row[3]);
      const cells = row.slice(4).map((c) => String(c ?? '').replace(/\\\*/g, '*').trim());
      if (!regNo) continue;

      if (!resultsMap.has(regNo)) {
        resultsMap.set(regNo, {
          registrationNumber: regNo,
          semester: parseSemesterNumber('', fileName) || 6,
          exam: '',
          studentName,
          collegeName: '',
          courseName: '',
          remarks: '',
          sgpa: null,
          cgpa: null,
          subjects: [],
          totalObtained: 0,
          totalMaximum: 0,
          percentage: 0,
          sourceFile: fileName,
        });
      }
      const rec = resultsMap.get(regNo);
      if (!rec.studentName && studentName) rec.studentName = studentName;

      // Table 1: Metadata
      if (tableNum === 1) {
        const c0 = cells[0] || '';
        const c1 = cells[1] || '';
        if (/^semester:/i.test(c0)) {
          const s = parseSemesterNumber(c0, fileName);
          if (s) rec.semester = s;
        }
        if (/examination/i.test(c1)) {
          rec.exam = c1.replace(/^examination[^:]*:\s*/i, '').trim();
        }
        if (/^college\s*name/i.test(c0) && c1) rec.collegeName = c1;
        if (/^course\s*name/i.test(c0) && c1) rec.courseName = c1;
      }

      // Table 4: SGPA / CGPA
      const key = `${regNo}::${tableNum}`;
      if (rowNum === 1) {
        tableHeaders.set(key, cells.map((c) => c.toUpperCase()));
      } else if (cells[0] && cells[0].toUpperCase() === 'SGPA') {
        const hdr = tableHeaders.get(key) || [];
        const cgpaIdx = hdr.indexOf('CUR. CGPA');
        if (cgpaIdx >= 0) {
          const cgpaVal = parseNum(cells[cgpaIdx]);
          if (cgpaVal !== null) rec.cgpa = cgpaVal;
        }
        const romanKey = Object.keys(ROMAN_TO_NUM).find((k) => ROMAN_TO_NUM[k] === rec.semester);
        const semIdx = romanKey ? hdr.indexOf(romanKey) : -1;
        if (semIdx >= 0) {
          const sgpaVal = parseNum(cells[semIdx]);
          if (sgpaVal !== null) rec.sgpa = sgpaVal;
        }
      }

      // Fallback subject parsing from Portal Tables if `Subject Marks` sheet is missing
      if (!hasSubjectMarks && (tableNum === 2 || tableNum === 3) && rowNum > 1 && cells[0]) {
        const code = cells[0].toUpperCase();
        const name = cells[1] || code;
        const ese = parseNum(cells[2]);
        const ia = parseNum(cells[3]);
        let obtained = parseNum(cells[4]);
        if (obtained === null && ese !== null && ia !== null) obtained = ese + ia;
        const grade = String(cells[5] || '').trim().toUpperCase();
        const credit = parseNum(cells[6]);
        const isPractical = tableNum === 3 || code.endsWith('P') || /\blab\b/i.test(name);
        const maximum = inferMaxMarks(isPractical, ese, ia, obtained, grade, name);

        if (!subjectsByReg.has(regNo)) subjectsByReg.set(regNo, []);
        subjectsByReg.get(regNo).push({
          code,
          name,
          type: isPractical ? 'Practical' : 'Theory',
          ese,
          ia,
          obtained: obtained ?? 0,
          maximum,
          grade,
          credit,
        });
      }
    }
  }

  // 4. Parse `University Ranks` sheet (if present)
  const univRanksByReg = new Map();
  if (hasUniversityRanks) {
    const rankRows = XLSX.utils.sheet_to_json(wb.Sheets['University Ranks'], { defval: '' });
    for (const raw of rankRows) {
      const regNo = String(raw['Registration No'] || '').trim().replace(/[^0-9A-Za-z]/g, '');
      if (!regNo) continue;
      const cgpaRank = parseNum(raw['Univ CGPA Rank']);
      const sgpaRank = parseNum(raw['Univ SGPA Rank']);
      const eseRank = parseNum(raw['Univ ESE Rank']);
      const collegeRank = parseNum(raw['Univ Clg Rank']);
      const totalStudents = parseNum(raw['Univ Total Students']);
      univRanksByReg.set(regNo, {
        cgpaRank,
        sgpaRank,
        eseRank,
        collegeRank,
        totalStudents,
      });
    }
  }

  const parsedRecords = [];
  for (const [regNo, rec] of resultsMap.entries()) {
    const subjects = subjectsByReg.get(regNo) || [];
    if (subjects.length === 0) continue;
    rec.subjects = subjects;
    rec.totalObtained = Number(subjects.reduce((s, x) => s + x.obtained, 0).toFixed(2));
    rec.totalMaximum = Number(subjects.reduce((s, x) => s + x.maximum, 0).toFixed(2));
    rec.percentage = rec.totalMaximum > 0 ? Number(((rec.totalObtained / rec.totalMaximum) * 100).toFixed(2)) : 0;
    if (univRanksByReg.has(regNo)) {
      rec.universityRank = univRanksByReg.get(regNo);
    }
    parsedRecords.push(rec);
  }

  return parsedRecords;
}

let cache = { signature: '', records: [], files: [], semesters: [] };

function loadAllSpreadsheets() {
  if (!fs.existsSync(DATA_DIR)) {
    fs.mkdirSync(DATA_DIR, { recursive: true });
  }

  // Load CSVs first, then Excel (.xls/.xlsx) so newer/richer Excel workbooks take precedence on duplicate keys
  const fileNames = fs
    .readdirSync(DATA_DIR)
    .filter((f) => /\.(csv|xlsx|xls)$/i.test(f))
    .sort((a, b) => {
      const aXls = /\.(xlsx|xls)$/i.test(a) ? 1 : 0;
      const bXls = /\.(xlsx|xls)$/i.test(b) ? 1 : 0;
      if (aXls !== bXls) return aXls - bXls;
      return a.localeCompare(b);
    });

  const signature = fileNames
    .map((f) => {
      const stat = fs.statSync(path.join(DATA_DIR, f));
      return `${f}:${stat.size}:${stat.mtimeMs}`;
    })
    .join('|');

  if (signature === cache.signature) return cache;

  const map = new Map(); // key: `${regNo}::${semester}`

  function mergeRecord(parsed) {
    const key = `${parsed.registrationNumber}::${parsed.semester}`;
    const existing = map.get(key);
    if (!existing) {
      map.set(key, parsed);
      return;
    }
    const exTs = existing.capturedAt ? Date.parse(existing.capturedAt) : NaN;
    const nwTs = parsed.capturedAt ? Date.parse(parsed.capturedAt) : NaN;
    if (Number.isFinite(exTs) && Number.isFinite(nwTs)) {
      if (nwTs >= exTs) map.set(key, parsed);
    } else if (Number.isFinite(nwTs) && !Number.isFinite(exTs)) {
      map.set(key, parsed);
    } else if (!Number.isFinite(nwTs) && Number.isFinite(exTs)) {
      // keep existing newer timestamped record
    } else {
      map.set(key, parsed);
    }
  }

  for (const fileName of fileNames) {
    const filePath = path.join(DATA_DIR, fileName);

    if (/\.csv$/i.test(fileName)) {
      const raw = fs.readFileSync(filePath, 'utf8');
      const rows = parseCsvText(raw);
      if (rows.length >= 2) {
        const headers = rows[0];
        const objects = rows.slice(1).map((r) => rowToObject(headers, r));
        for (const obj of objects) {
          const parsed = obj.tables_json
            ? parseBeuTablesRow(obj, fileName)
            : parseGenericRow(obj, fileName);
          if (!parsed) continue;
          mergeRecord(parsed);
        }
      }
    } else {
      const wb = XLSX.readFile(filePath);
      const beuRecords = parseBeuWorkbook(wb, fileName);
      if (beuRecords !== null) {
        for (const parsed of beuRecords) {
          mergeRecord(parsed);
        }
      } else {
        for (const sheetName of wb.SheetNames) {
          const sheet = wb.Sheets[sheetName];
          const jsonRows = XLSX.utils.sheet_to_json(sheet, { defval: '' });
          for (const r of jsonRows) {
            const normalized = {};
            for (const [k, v] of Object.entries(r)) {
              normalized[String(k || '').replace(/^\uFEFF/, '').trim().toLowerCase()] = v;
            }
            const parsed = parseGenericRow(normalized, fileName);
            if (!parsed) continue;
            mergeRecord(parsed);
          }
        }
      }
    }
  }

  const records = Array.from(map.values());
  const semesters = Array.from(new Set(records.map((r) => r.semester))).sort((a, b) => a - b);

  cache = { signature, records, files: fileNames, semesters };
  return cache;
}

function normalizeBranch(name) {
  return String(name || '').trim().replace(/\s+/g, ' ').toLowerCase();
}

function computeBranchRank(targetCourse, targetScore, peerEntries) {
  const normBranch = normalizeBranch(targetCourse);
  if (!normBranch || !Number.isFinite(targetScore)) return null;

  const sameBranch = peerEntries.filter(
    (p) => normalizeBranch(p.courseName) === normBranch && Number.isFinite(p.score)
  );
  if (sameBranch.length === 0) return null;

  // Standard competition ranking (ties share the same rank: 1, 2, 2, 4)
  const higherCount = sameBranch.filter((p) => p.score > targetScore).length;
  const rank = higherCount + 1;
  const topScore = Math.max(...sameBranch.map((p) => p.score));

  return {
    rank,
    totalInBranch: sameBranch.length,
    branch: String(targetCourse).trim(),
    topValue: Number(topScore.toFixed(2)),
    topPercentage: Number(topScore.toFixed(2)),
    tied: sameBranch.filter((p) => p.score === targetScore).length > 1,
  };
}

app.use(express.static(path.join(__dirname, 'public')));

app.get('/api/meta', (_req, res) => {
  const db = loadAllSpreadsheets();
  res.json({
    ok: true,
    availableSemesters: db.semesters,
  });
});

function sanitizeRecord(rec) {
  if (!rec) return rec;
  const { sourceFile: _omit, capturedAt: _omitTs, ...rest } = rec;
  return rest;
}

app.get('/api/result', (req, res) => {
  const regNo = String(req.query.regNo || '').trim().replace(/[^0-9A-Za-z]/g, '');
  const semRaw = String(req.query.sem || '').trim().toLowerCase();

  if (!regNo) {
    return res.status(400).json({ ok: false, error: 'Please enter a registration number.' });
  }
  if (!semRaw) {
    return res.status(400).json({ ok: false, error: 'Please select a semester.' });
  }

  const db = loadAllSpreadsheets();
  if (db.records.length === 0) {
    return res.status(404).json({
      ok: false,
      error: 'Results are currently unavailable. Please try again later.',
    });
  }

  if (semRaw === 'all') {
    const matches = db.records
      .filter((r) => r.registrationNumber === regNo)
      .sort((a, b) => a.semester - b.semester);

    if (matches.length === 0) {
      return res.status(404).json({
        ok: false,
        error: `No results found for registration number ${regNo}.`,
      });
    }

    const withMarks = matches.filter((m) => m.totalObtained !== null && m.totalMaximum > 0);
    const totalObtained = Number(withMarks.reduce((s, m) => s + m.totalObtained, 0).toFixed(2));
    const totalMaximum = Number(withMarks.reduce((s, m) => s + m.totalMaximum, 0).toFixed(2));
    const overallPercentage =
      totalMaximum > 0 ? Number(((totalObtained / totalMaximum) * 100).toFixed(2)) : null;

    // Group all students by registration number to rank combined percentage & latest CGPA within same branch
    const byStudent = new Map();
    for (const r of db.records) {
      if (!byStudent.has(r.registrationNumber)) {
        byStudent.set(r.registrationNumber, {
          courseName: r.courseName,
          obtained: 0,
          maximum: 0,
          fallbackPct: null,
          latestCgpa: null,
          latestCgpaSem: -1,
        });
      }
      const acc = byStudent.get(r.registrationNumber);
      if (!acc.courseName && r.courseName) acc.courseName = r.courseName;
      if (r.totalObtained !== null && r.totalMaximum > 0) {
        acc.obtained += r.totalObtained;
        acc.maximum += r.totalMaximum;
      } else if (Number.isFinite(r.percentage)) {
        acc.fallbackPct = r.percentage;
      }
      if (Number.isFinite(r.cgpa) && r.semester >= acc.latestCgpaSem) {
        acc.latestCgpa = r.cgpa;
        acc.latestCgpaSem = r.semester;
      }
    }
    const studentList = Array.from(byStudent.values());
    const pctPeers = studentList.map((acc) => ({
      courseName: acc.courseName,
      score: acc.maximum > 0 ? Number(((acc.obtained / acc.maximum) * 100).toFixed(2)) : acc.fallbackPct,
    }));
    const cgpaPeers = studentList.map((acc) => ({
      courseName: acc.courseName,
      score: acc.latestCgpa,
    }));
    const latestCgpaMatch = [...matches]
      .reverse()
      .find((m) => Number.isFinite(m.cgpa));
    const latestCgpa = latestCgpaMatch ? latestCgpaMatch.cgpa : null;

    const branchRank = computeBranchRank(matches[0].courseName, overallPercentage, pctPeers);
    const cgpaRank = computeBranchRank(matches[0].courseName, latestCgpa, cgpaPeers);
    const latestUnivRankMatch = [...matches].reverse().find((m) => m.universityRank);
    const universityRank = latestUnivRankMatch ? latestUnivRankMatch.universityRank : null;
    const includedSemesters = matches.map((m) => m.semester);
    const isCompleteTill6th = [1, 2, 3, 4, 5, 6].every((s) => includedSemesters.includes(s));

    return res.json({
      ok: true,
      mode: 'all',
      registrationNumber: regNo,
      studentName: matches[0].studentName,
      collegeName: matches[0].collegeName,
      courseName: matches[0].courseName,
      totalObtained,
      totalMaximum,
      overallPercentage,
      cgpa: latestCgpa,
      cgpaSem: latestCgpaMatch ? latestCgpaMatch.semester : null,
      includedSemesters,
      semestersCount: matches.length,
      isCompleteTill6th,
      branchRank,
      cgpaRank,
      universityRank,
      semesters: matches.map(sanitizeRecord),
    });
  }

  const semNum = Number(semRaw);
  if (!Number.isInteger(semNum) || semNum < 1 || semNum > 8) {
    return res.status(400).json({ ok: false, error: 'Invalid semester selected.' });
  }

  const record = db.records.find(
    (r) => r.registrationNumber === regNo && r.semester === semNum
  );

  if (!record) {
    return res.status(404).json({
      ok: false,
      error: `No Semester ${semNum} result found for registration number ${regNo}.`,
    });
  }

  const semRecords = db.records.filter((r) => r.semester === semNum);
  const pctPeers = semRecords.map((r) => ({ courseName: r.courseName, score: r.percentage }));
  const cgpaPeers = semRecords.map((r) => ({ courseName: r.courseName, score: r.cgpa }));
  const branchRank = computeBranchRank(record.courseName, record.percentage, pctPeers);
  const cgpaRank = computeBranchRank(record.courseName, record.cgpa, cgpaPeers);

  return res.json({
    ok: true,
    mode: 'single',
    record: {
      ...sanitizeRecord(record),
      branchRank,
      cgpaRank,
    },
  });
});

app.get('/api/overall/summary', (req, res) => {
  const db = loadAllSpreadsheets();
  const branchFilter = normalizeBranch(req.query.branch || '');
  const fullOnly = String(req.query.fullOnly || '').toLowerCase() === 'true';

  const byStudent = new Map();
  for (const r of db.records) {
    if (r.semester > 6) continue;
    if (!byStudent.has(r.registrationNumber)) {
      byStudent.set(r.registrationNumber, {
        registrationNumber: r.registrationNumber,
        studentName: r.studentName,
        collegeName: r.collegeName,
        courseName: r.courseName,
        obtained: 0,
        maximum: 0,
        semesters: [],
        latestCgpa: null,
        latestCgpaSem: -1,
        universityRank: null,
        hasFail: false,
      });
    }
    const acc = byStudent.get(r.registrationNumber);
    if (!acc.studentName && r.studentName) acc.studentName = r.studentName;
    if (!acc.collegeName && r.collegeName) acc.collegeName = r.collegeName;
    if (!acc.courseName && r.courseName) acc.courseName = r.courseName;
    if (r.totalObtained !== null && r.totalMaximum > 0) {
      acc.obtained += r.totalObtained;
      acc.maximum += r.totalMaximum;
    }
    if (!acc.semesters.includes(r.semester)) acc.semesters.push(r.semester);
    if (Number.isFinite(r.cgpa) && r.semester >= acc.latestCgpaSem) {
      acc.latestCgpa = r.cgpa;
      acc.latestCgpaSem = r.semester;
    }
    if (r.universityRank) acc.universityRank = r.universityRank;
    if (/fail/i.test(r.remarks || '')) acc.hasFail = true;
  }

  let rows = Array.from(byStudent.values()).map((acc) => {
    const includedSemesters = acc.semesters.sort((a, b) => a - b);
    const totalObtained = Number(acc.obtained.toFixed(2));
    const totalMaximum = Number(acc.maximum.toFixed(2));
    const overallPercentage =
      totalMaximum > 0 ? Number(((totalObtained / totalMaximum) * 100).toFixed(2)) : null;
    const isCompleteTill6th = [1, 2, 3, 4, 5, 6].every((s) => includedSemesters.includes(s));
    return {
      registrationNumber: acc.registrationNumber,
      studentName: acc.studentName,
      courseName: acc.courseName,
      totalObtained,
      totalMaximum,
      overallPercentage,
      cgpa: acc.latestCgpa,
      includedSemesters,
      semestersCount: includedSemesters.length,
      isCompleteTill6th,
      universityRank: acc.universityRank,
      hasFail: acc.hasFail,
    };
  });

  const branches = Array.from(
    new Set(rows.map((r) => String(r.courseName || '').trim()).filter(Boolean))
  ).sort((a, b) => a.localeCompare(b));

  // Default to Cyber Security (branch with multi-semester coverage) if no filter supplied
  const activeBranch = branchFilter
    ? branches.find((b) => normalizeBranch(b) === branchFilter) || ''
    : branches.find((b) => /cyber/i.test(b)) || branches[0] || '';

  if (activeBranch) {
    rows = rows.filter((r) => normalizeBranch(r.courseName) === normalizeBranch(activeBranch));
  }

  const pctPeers = rows.map((r) => ({ courseName: r.courseName, score: r.overallPercentage }));
  const cgpaPeers = rows.map((r) => ({ courseName: r.courseName, score: r.cgpa }));
  rows = rows.map((r) => ({
    ...r,
    pctRank: computeBranchRank(r.courseName, r.overallPercentage, pctPeers)?.rank ?? null,
    cgpaRank: computeBranchRank(r.courseName, r.cgpa, cgpaPeers)?.rank ?? null,
  }));

  const completeCount = rows.filter((r) => r.isCompleteTill6th).length;
  if (fullOnly) {
    rows = rows.filter((r) => r.isCompleteTill6th);
  }

  rows.sort((a, b) => {
    if (b.overallPercentage !== a.overallPercentage) {
      return (b.overallPercentage ?? -1) - (a.overallPercentage ?? -1);
    }
    return a.registrationNumber.localeCompare(b.registrationNumber);
  });

  return res.json({
    ok: true,
    activeBranch,
    branches,
    totalStudents: pctPeers.length,
    completeCount,
    students: rows,
  });
});

function getNetworkUrls(port) {
  const urls = [];
  const nets = os.networkInterfaces();
  for (const name of Object.keys(nets)) {
    for (const net of nets[name] || []) {
      const isIpv4 = net.family === 'IPv4' || net.family === 4;
      if (isIpv4 && !net.internal) {
        urls.push(`http://${net.address}:${port}`);
      }
    }
  }
  return urls;
}

app.listen(PORT, '0.0.0.0', () => {
  const db = loadAllSpreadsheets();
  const netUrls = getNetworkUrls(PORT);
  console.log(`BEU Percentage Viewer running:`);
  console.log(`  Local:   http://localhost:${PORT}`);
  if (netUrls.length > 0) {
    for (const u of netUrls) {
      console.log(`  Network: ${u}`);
    }
  } else {
    console.log(`  Network: (no active non-internal IPv4 interface found)`);
  }
  console.log(`Loaded ${db.records.length} record(s) from: ${db.files.join(', ') || '(no files in data/)'}`);
  console.log(`Available semesters: ${db.semesters.join(', ') || 'none'}`);
});
