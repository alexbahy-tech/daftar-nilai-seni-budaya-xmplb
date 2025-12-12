// Global variables
const SPREADSHEET_ID = '1IQRfYhpVVix1vq_eQ_hVUs5adGKyGxJjJkWA3BLlSI0'; // GANTI dengan ID Spreadsheet Anda!
const SHEET_NAME = 'Sheet1';
const SETTINGS_SHEET_NAME = 'Settings';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Sistem Daftar Nilai - ' + getClassAndSubject().className)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Get settings
 */
function getClassAndSubject() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let settingsSheet = ss.getSheetByName(SETTINGS_SHEET_NAME);

  if (!settingsSheet) {
    settingsSheet = ss.insertSheet(SETTINGS_SHEET_NAME);
    const defaults = [
      ['className', 'Kelas X Teknik Jaringan Komputer dan Telekomunikasi 2'],
      ['subjectName', 'Bahasa Inggris'],
      ['schoolName', 'SMK Negeri 1'],
      ['teacherName', ''],
      ['semester', 'Ganjil'],
      ['academicYear', '2025/2026']
    ];
    settingsSheet.getRange(1, 1, defaults.length, 2).setValues(defaults);
  }

  const settingsRange = settingsSheet.getRange('A1:B6').getValues();
  const settings = {};
  settingsRange.forEach(row => {
    if (row[0]) settings[row[0]] = row[1] || '';
  });

  return {
    className: settings.className || 'Kelas X TKJ 2',
    subjectName: settings.subjectName || 'Bahasa Inggris',
    schoolName: settings.schoolName || 'SMK Negeri 1',
    teacherName: settings.teacherName || '',
    semester: settings.semester || 'Ganjil',
    academicYear: settings.academicYear || '2025/2026'
  };
}

/**
 * Update settings
 */
function updateSettings(settingsData) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let settingsSheet = ss.getSheetByName(SETTINGS_SHEET_NAME);

    if (!settingsSheet) {
      settingsSheet = ss.insertSheet(SETTINGS_SHEET_NAME);
    }

    const updates = [
      ['className', settingsData.className],
      ['subjectName', settingsData.subjectName],
      ['schoolName', settingsData.schoolName],
      ['teacherName', settingsData.teacherName],
      ['semester', settingsData.semester],
      ['academicYear', settingsData.academicYear]
    ];

    settingsSheet.getRange(1, 1, updates.length, 2).setValues(updates);

    return { success: true, message: "Pengaturan berhasil disimpan!" };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

/**
 * Initialize sheet headers if not exists
 */
function initializeSheetHeaders() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }

  // Check if headers exist
  const lastRow = sheet.getLastRow();
  if (lastRow === 0 || !sheet.getRange(1, 1).getValue()) {
    const headers = [
      'No', 'Nama', 'NIS', 'NISN', 'L/P',
      'F1', 'F2', 'F3', 'F4', 'F5', 'Rata-rata Formatif',
      'S1', 'S2', 'S3', 'Rata-rata Sumatif',
      'Nilai Akhir', 'Nilai Rapor'
    ];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

    // Format headers
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#f1f3f4');
  }
}

/**
 * Get all valid student rows and sort them properly
 */
function getAllStudentData() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);

  // Initialize headers if sheet is empty
  initializeSheetHeaders();

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) return [];

  // Get all data from row 2 onwards
  const dataRange = sheet.getRange(2, 1, lastRow - 1, 17);
  const values = dataRange.getValues();

  // Filter out empty rows and create student objects
  const students = [];
  values.forEach((row, index) => {
    // Check if row has valid student data (nama must exist and not empty)
    if (row[1] && row[1].toString().trim() !== '') {
      students.push({
        originalRowIndex: index + 2, // Original position in sheet
        nama: row[1],
        nis: row[2],
        nisn: row[3],
        jk: row[4],
        formatif: {
          f1: row[5] || 0,
          f2: row[6] || 0,
          f3: row[7] || 0,
          f4: row[8] || 0,
          f5: row[9] || 0,
          rataRata: row[10] || 0
        },
        sumatif: {
          s1: row[11] || 0,
          s2: row[12] || 0,
          s3: row[13] || 0,
          rataRata: row[14] || 0
        },
        akhirSemester: row[15] || 0,
        nilaiRapor: row[16] || 0
      });
    }
  });

  // Sort students by name to ensure consistent ordering
  students.sort((a, b) => a.nama.localeCompare(b.nama));

  // Add sequential numbering and new row index
  return students.map((student, index) => ({
    ...student,
    no: index + 1,
    rowIndex: index + 2 // New sequential row position
  }));
}

/**
 * Reorganize sheet data to remove gaps and ensure proper ordering
 */
function reorganizeSheetData() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);

  // Get all valid student data
  const students = getAllStudentData();

  if (students.length === 0) {
    // Clear all data except headers
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, 17).clear();
    }
    return;
  }

  // Clear existing data (except headers)
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, 17).clear();
  }

  // Prepare new organized data
  const newData = students.map((student, index) => [
    index + 1, // Sequential number
    student.nama,
    student.nis,
    student.nisn,
    student.jk,
    student.formatif.f1,
    student.formatif.f2,
    student.formatif.f3,
    student.formatif.f4,
    student.formatif.f5,
    student.formatif.rataRata,
    student.sumatif.s1,
    student.sumatif.s2,
    student.sumatif.s3,
    student.sumatif.rataRata,
    student.akhirSemester,
    student.nilaiRapor
  ]);

  // Write organized data back to sheet
  if (newData.length > 0) {
    sheet.getRange(2, 1, newData.length, 17).setValues(newData);
  }
}

/**
 * Validate student data for duplicates
 */
function validateStudentData(newStudents, existingStudents = null) {
  const errors = [];

  // Get existing students if not provided
  if (!existingStudents) {
    existingStudents = getAllStudentData();
  }

  // Check for duplicates within new students
  const newNIS = new Set();
  const newNISN = new Set();

  newStudents.forEach((student, index) => {
    // Check required fields
    if (!student.nama || !student.nis || !student.nisn || !student.jk) {
      errors.push(`Siswa ke-${index + 1}: Semua field wajib diisi!`);
      return;
    }

    // Trim whitespace
    student.nama = student.nama.trim();
    student.nis = student.nis.trim();
    student.nisn = student.nisn.trim();

    // Check duplicates within new students
    if (newNIS.has(student.nis)) {
      errors.push(`Siswa ke-${index + 1}: NIS ${student.nis} duplikat dalam input!`);
    } else {
      newNIS.add(student.nis);
    }

    if (newNISN.has(student.nisn)) {
      errors.push(`Siswa ke-${index + 1}: NISN ${student.nisn} duplikat dalam input!`);
    } else {
      newNISN.add(student.nisn);
    }

    // Check duplicates with existing students
    const nisExists = existingStudents.some(existing => existing.nis.toString() === student.nis);
    const nisnExists = existingStudents.some(existing => existing.nisn.toString() === student.nisn);

    if (nisExists) {
      errors.push(`Siswa ke-${index + 1}: NIS ${student.nis} sudah ada!`);
    }

    if (nisnExists) {
      errors.push(`Siswa ke-${index + 1}: NISN ${student.nisn} sudah ada!`);
    }
  });

  return errors;
}

/**
 * Add multiple students at once
 */
function addMultipleStudents(studentsData) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);

    // Initialize headers if needed
    initializeSheetHeaders();

    // Get existing students
    const existingStudents = getAllStudentData();

    // Validate all student data
    const validationErrors = validateStudentData(studentsData, existingStudents);
    if (validationErrors.length > 0) {
      throw new Error(validationErrors.join('\n'));
    }

    // Combine existing and new students, then sort
    const allStudents = [...existingStudents, ...studentsData.map(student => ({
      nama: student.nama.trim(),
      nis: student.nis.trim(),
      nisn: student.nisn.trim(),
      jk: student.jk,
      formatif: { f1: 0, f2: 0, f3: 0, f4: 0, f5: 0, rataRata: 0 },
      sumatif: { s1: 0, s2: 0, s3: 0, rataRata: 0 },
      akhirSemester: 0,
      nilaiRapor: 0
    }))];

    // Sort by name
    allStudents.sort((a, b) => a.nama.localeCompare(b.nama));

    // Clear existing data (except headers)
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, 17).clear();
    }

    // Prepare data for insertion
    const newData = allStudents.map((student, index) => [
      index + 1, // Sequential number
      student.nama,
      student.nis,
      student.nisn,
      student.jk,
      student.formatif.f1,
      student.formatif.f2,
      student.formatif.f3,
      student.formatif.f4,
      student.formatif.f5,
      student.formatif.rataRata,
      student.sumatif.s1,
      student.sumatif.s2,
      student.sumatif.s3,
      student.sumatif.rataRata,
      student.akhirSemester,
      student.nilaiRapor
    ]);

    // Insert all data at once
    if (newData.length > 0) {
      sheet.getRange(2, 1, newData.length, 17).setValues(newData);
    }

    return {
      success: true,
      message: `${studentsData.length} siswa berhasil ditambahkan!`,
      count: studentsData.length
    };

  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

/**
 * Add new student
 */
function addNewStudent(studentData) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);

    // Initialize headers if needed
    initializeSheetHeaders();

    // Validate single student
    const validationErrors = validateStudentData([studentData]);
    if (validationErrors.length > 0) {
      throw new Error(validationErrors[0]);
    }

    // Get current students and add new one
    const existingStudents = getAllStudentData();
    const allStudents = [...existingStudents, {
      nama: studentData.nama.trim(),
      nis: studentData.nis.trim(),
      nisn: studentData.nisn.trim(),
      jk: studentData.jk,
      formatif: { f1: 0, f2: 0, f3: 0, f4: 0, f5: 0, rataRata: 0 },
      sumatif: { s1: 0, s2: 0, s3: 0, rataRata: 0 },
      akhirSemester: 0,
      nilaiRapor: 0
    }];

    // Sort and reorganize
    allStudents.sort((a, b) => a.nama.localeCompare(b.nama));

    // Clear and rewrite all data
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, 17).clear();
    }

    const newData = allStudents.map((student, index) => [
      index + 1,
      student.nama,
      student.nis,
      student.nisn,
      student.jk,
      student.formatif.f1,
      student.formatif.f2,
      student.formatif.f3,
      student.formatif.f4,
      student.formatif.f5,
      student.formatif.rataRata,
      student.sumatif.s1,
      student.sumatif.s2,
      student.sumatif.s3,
      student.sumatif.rataRata,
      student.akhirSemester,
      student.nilaiRapor
    ]);

    if (newData.length > 0) {
      sheet.getRange(2, 1, newData.length, 17).setValues(newData);
    }

    return { success: true, message: `Siswa ${studentData.nama} berhasil ditambahkan!` };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

/**
 * Update sequential numbering efficiently
 */
function updateSequentialNumbering(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  // Get all names to count valid students
  const nameColumn = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
  let studentNumber = 1;

  for (let i = 0; i < nameColumn.length; i++) {
    const name = nameColumn[i][0];
    if (name && name.toString().trim() !== '') {
      sheet.getRange(i + 2, 1).setValue(studentNumber);
      studentNumber++;
    }
  }
}

/**
 * Update student data
 */
function updateStudentData(studentData) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);

    if (!studentData.nama || !studentData.nis || !studentData.nisn || !studentData.jk) {
      throw new Error('Semua field wajib diisi!');
    }

    // Trim whitespace
    studentData.nama = studentData.nama.trim();
    studentData.nis = studentData.nis.trim();
    studentData.nisn = studentData.nisn.trim();

    // Find the student in current data (using originalRowIndex for comparison)
    const existingData = getAllStudentData();
    // Re-find the current student's original row index based on the input rowIndex (which is the current sorted index)
    const currentStudent = existingData.find(student => student.rowIndex === parseInt(studentData.rowIndex));

    if (!currentStudent) {
        throw new Error('Data siswa tidak ditemukan atau data sheet telah berubah. Silakan refresh.');
    }

    const originalRowIndex = currentStudent.originalRowIndex;


    // Check for duplicates excluding current student
    const nisExists = existingData.some(student =>
      student.nis.toString() === studentData.nis.toString() &&
      student.originalRowIndex !== originalRowIndex
    );
    const nisnExists = existingData.some(student =>
      student.nisn.toString() === studentData.nisn.toString() &&
      student.originalRowIndex !== originalRowIndex
    );

    if (nisExists) throw new Error('NIS sudah ada!');
    if (nisnExists) throw new Error('NISN sudah ada!');

    // Update the student data in the actual sheet row (originalRowIndex)
    sheet.getRange(originalRowIndex, 2, 1, 4).setValues([[
      studentData.nama, studentData.nis, studentData.nisn, studentData.jk
    ]]);

    // Reorganize sheet (sort and renumber)
    reorganizeSheetData();

    return { success: true, message: `Data siswa berhasil diperbarui!` };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

/**
 * Delete student with optimized removal
 */
function deleteStudent(rowIndex) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);

    // Get the student data to find the original row index
    const currentStudents = getAllStudentData();
    const studentToDelete = currentStudents.find(student => student.rowIndex === parseInt(rowIndex));

    if (!studentToDelete) {
        throw new Error('Data siswa tidak ditemukan atau sudah terhapus. Silakan refresh.');
    }
    
    const originalRowIndex = studentToDelete.originalRowIndex;
    const studentName = studentToDelete.nama;
    
    if (originalRowIndex < 2) {
         throw new Error('Indeks baris tidak valid.');
    }

    // Delete the row directly using the original (unsorted) index
    sheet.deleteRow(originalRowIndex);

    // Reorganize sheet to fix sorting and numbering
    reorganizeSheetData();

    return { success: true, message: `Siswa ${studentName} berhasil dihapus!` };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

/**
 * Save grades with proper data mapping
 */
function saveGrades(gradeData, type) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);

    // Get current organized student data
    const currentStudents = getAllStudentData();

    if (currentStudents.length !== gradeData.length) {
      throw new Error('Data tidak sinkron. Silakan refresh halaman.');
    }

    // Prepare data map for bulk update
    const updates = [];

    gradeData.forEach((student, index) => {
      const currentStudent = currentStudents[index];
      // Use originalRowIndex to ensure correct data placement, even if the list was sorted/reorganized after load
      const originalRowIndex = currentStudent.originalRowIndex;
      
      let startCol, numCols, values, avgCol, calculateAvg = false;

      if (type === 'formatif') {
        startCol = 6;
        numCols = 5;
        avgCol = 11;
        calculateAvg = true;
        
        values = [
          parseFloat(student.formatif.f1) || 0,
          parseFloat(student.formatif.f2) || 0,
          parseFloat(student.formatif.f3) || 0,
          parseFloat(student.formatif.f4) || 0,
          parseFloat(student.formatif.f5) || 0
        ];
        
      } else if (type === 'sumatif') {
        startCol = 12;
        numCols = 3;
        avgCol = 15;
        calculateAvg = true;
        
        values = [
          parseFloat(student.sumatif.s1) || 0,
          parseFloat(student.sumatif.s2) || 0,
          parseFloat(student.sumatif.s3) || 0
        ];
        
      } else if (type === 'akhir') {
        startCol = 16;
        numCols = 1;
        avgCol = 17;
        
        values = [parseFloat(student.akhirSemester) || 0];
      } else {
          return; // Skip invalid type
      }
      
      // Update primary values (F1-F5, S1-S3, or Akhir Semester)
      sheet.getRange(originalRowIndex, startCol, 1, numCols).setValues([values]);
      
      if (calculateAvg) {
        // Calculate and save average
        const validValues = values.filter(v => v > 0);
        const average = validValues.length > 0 ? 
          validValues.reduce((sum, val) => sum + val, 0) / validValues.length : 0;
        sheet.getRange(originalRowIndex, avgCol).setValue(average);
      }
      
      // Special calculation for Nilai Rapor (only triggered by 'akhir' data save)
      if (type === 'akhir') {
        // Fetch current Sumatif Avg (Col O / 15)
        const sumatifAvg = sheet.getRange(originalRowIndex, 15).getValue() || 0;
        const finalScore = values[0]; // Nilai Akhir Semester (Col P / 16)
        
        // Nilai Rapor = (Sumatif Avg * 0.6) + (Nilai Akhir * 0.4)
        const nilaiRapor = (sumatifAvg * 0.6) + (finalScore * 0.4);
        sheet.getRange(originalRowIndex, 17).setValue(nilaiRapor);
      }
    });

    // Reorganize sheet to ensure numbering is correct after saving
    reorganizeSheetData();

    return { success: true, message: `Data ${type} berhasil disimpan!` };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function saveFormatifData(formatifData) { return saveGrades(formatifData, 'formatif'); }
function saveSumatifData(sumatifData) { return saveGrades(sumatifData, 'sumatif'); }
function saveAkhirSemesterData(akhirData) { return saveGrades(akhirData, 'akhir'); }

/**
 * Reset all grades
 */
function resetAllGrades() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);

    const students = getAllStudentData();
    if (students.length === 0) {
      return { success: true, message: "Tidak ada data untuk direset!" };
    }

    // Clear all data from column F (6) to column Q (17) for all students
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.getRange(2, 6, lastRow - 1, 12).clearContent();
    }
    
    return { success: true, message: "Semua nilai berhasil direset!" };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

/**
 * Generate printable HTML preview
 */
function getPreviewHTML() {
  const settings = getClassAndSubject();
  const students = getAllStudentData();
  
  // Konten HTML yang akan dipublikasikan/dicetak
  let html = `
    <!DOCTYPE html>
    <html>
    <head>
      <meta charset="UTF-8">
      <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        body { font-family: Arial, sans-serif; padding: 20px; }
        .header { text-align: center; margin-bottom: 30px; }
        h1 { color: #333; margin-bottom: 10px; }
        .info { color: #666; margin-bottom: 5px; }
        table { width: 100%; border-collapse: collapse; margin-top: 20px; }
        th, td { padding: 6px; text-align: center; border: 1px solid #ddd; font-size: 11px; }
        th { background-color: #f5f5f5; }
        tr:nth-child(even) { background-color: #f9f9f9; }
        .nama { text-align: left !important; }
        @media print { 
            body { margin: 0; padding: 0; }
            .header { margin-bottom: 10px; }
            h1 { font-size: 16pt; }
            .info { font-size: 10pt; }
            table { font-size: 10pt; page-break-inside: auto; }
            tr { page-break-inside: avoid; page-break-after: auto; }
            thead { display: table-header-group; }
        }
      </style>
      <title>Cetak Daftar Nilai ${settings.className} ${settings.subjectName}</title>
    </head>
    <body>
      <div class="header">
        <h1>DAFTAR NILAI AKHIR</h1>
        <div class="info">Mata Pelajaran: ${settings.subjectName}</div>
        <div class="info">Kelas: ${settings.className}</div>
        <div class="info">Semester: ${settings.semester} Tahun Pelajaran: ${settings.academicYear}</div>
        <div class="info">Sekolah: ${settings.schoolName}</div>
        <div class="info">Guru Mata Pelajaran: ${settings.teacherName}</div>
      </div>
      
      <table>
        <thead>
          <tr>
            <th rowspan="2">No</th>
            <th rowspan="2" class="nama">Nama Siswa</th>
            <th rowspan="2">NIS/NISN</th>
            <th colspan="5">Formatif</th>
            <th rowspan="2">Rata-rata Formatif</th>
            <th colspan="3">Sumatif</th>
            <th rowspan="2">Rata-rata Sumatif</th>
            <th rowspan="2">Nilai Akhir Semester</th>
            <th rowspan="2">Nilai Rapor</th>
          </tr>
          <tr>
            <th>F1</th>
            <th>F2</th>
            <th>F3</th>
            <th>F4</th>
            <th>F5</th>
            <th>S1</th>
            <th>S2</th>
            <th>S3</th>
          </tr>
        </thead>
        <tbody>
  `;
  
  students.forEach(student => {
    html += `
      <tr>
        <td>${student.no}</td>
        <td class="nama">${student.nama}</td>
        <td>${student.nis || '-'} / ${student.nisn || '-'}</td>
        <td>${student.formatif.f1 || '-'}</td>
        <td>${student.formatif.f2 || '-'}</td>
        <td>${student.formatif.f3 || '-'}</td>
        <td>${student.formatif.f4 || '-'}</td>
        <td>${student.formatif.f5 || '-'}</td>
        <td>${student.formatif.rataRata ? parseFloat(student.formatif.rataRata).toFixed(1) : '-'}</td>
        <td>${student.sumatif.s1 || '-'}</td>
        <td>${student.sumatif.s2 || '-'}</td>
        <td>${student.sumatif.s3 || '-'}</td>
        <td>${student.sumatif.rataRata ? parseFloat(student.sumatif.rataRata).toFixed(1) : '-'}</td>
        <td>${student.akhirSemester || '-'}</td>
        <td>${student.nilaiRapor ? parseFloat(student.nilaiRapor).toFixed(1) : '-'}</td>
      </tr>
    `;
  });
  
  html += `
        </tbody>
      </table>
      
      <p style="text-align: right; margin-top: 30px; font-size: 12px;">Dicetak pada: ${new Date().toLocaleDateString('id-ID', {day: '2-digit', month: 'long', year: 'numeric', hour: '2-digit', minute: '2-digit'})}</p>
    </body>
    </html>
  `;
  
  return html;
}

/**
 * Generate Excel file (Base64) for download
 */
function downloadExcelAsBase64() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
  
  // Reorganize data first to ensure proper order
  reorganizeSheetData();

  // Create a temporary copy of the spreadsheet
  const tempSpreadsheet = SpreadsheetApp.create('TempNilai_' + new Date().getTime());
  const tempSheet = sheet.copyTo(tempSpreadsheet);
  
  // Delete the default Sheet1 created upon creation of a new Spreadsheet
  tempSpreadsheet.deleteSheet(tempSpreadsheet.getSheetByName('Sheet1'));
  
  // Rename the copied sheet and the spreadsheet to something user-friendly
  const settings = getClassAndSubject();
  tempSheet.setName(settings.subjectName);
  tempSpreadsheet.rename('Daftar Nilai ' + settings.className + ' - ' + settings.subjectName);
  
  // Save the temporary file to Blob
  const blob = tempSpreadsheet.getBlob();
  
  // Convert blob to Base64
  const base64Content = Utilities.base64Encode(blob.getBytes());
  
  // Delete the temporary file
  DriveApp.getFileById(tempSpreadsheet.getId()).setTrashed(true);
  
  return {
    content: base64Content,
    fileName: `Daftar Nilai ${settings.className} - ${settings.subjectName} (${settings.academicYear}).xlsx`
  };
}