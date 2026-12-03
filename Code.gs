/**
 * ============================================================
 *  PLATFORM UJIAN ONLINE - SDIT Nur Ikhlas
 *  Google Apps Script Backend (Code.gs)
 * ============================================================
 *
 *  Deskripsi:
 *    Backend API untuk platform ujian sekolah berbasis
 *    Google Sheets. Mendukung penjadwalan ujian, pengerjaan
 *    soal (PG, isian, uraian), penilaian otomatis PG,
 *    deteksi duplikat, dan notifikasi email.
 *
 *  Struktur Spreadsheet (auto-created):
 *    1. Config      - Pengaturan umum (nama sekolah, password, email)
 *    2. Schedule    - Jadwal & data soal ujian
 *    3. Responses_* - Jawaban siswa per mata pelajaran
 *    4. Rekap       - Ringkasan lintas mata pelajaran
 *
 *  Catatan:
 *    - Semua waktu menggunakan zona Asia/Jakarta (WIB)
 *    - POST body dikirim sebagai text/plain berisi JSON
 *    - ID Ujian berformat: "MATAKULIAH_YYYY-MM-DD"
 * ============================================================
 */

// ============================================================
//  KONFIGURASI DEFAULT
// ============================================================

var DEFAULT_CONFIG = {
  schoolName: "SDIT Nur Ikhlas",
  adminPassword: "sditnurikhlas2026",
  emailNotify: "andikabis.nis28@gmail.com"
};

var TIMEZONE = "Asia/Jakarta";

// Grace period (menit) setelah endTime, ujian masih bisa dikumpulkan
var GRACE_PERIOD_MINUTES = 15;


// ============================================================
//  ENTRY POINTS: doGet & doPost
// ============================================================

/**
 * Menangani semua request GET.
 * Parameter 'action' menentukan operasi yang dijalankan.
 *
 * Supported actions:
 *   - ping         : Cek koneksi API
 *   - getSchedule  : Ambil daftar jadwal ujian beserta status
 *   - getExam      : Ambil soal ujian (tanpa kunci jawaban)
 */
function doGet(e) {
  try {
    // Pastikan spreadsheet sudah di-setup
    setupSpreadsheet();

    var action = (e && e.parameter && e.parameter.action) ? e.parameter.action : "";

    switch (action) {

      case "ping":
        return jsonResponse({ success: true, message: "API ready" });

      case "getSchedule":
        return handleGetSchedule();

      case "getExam":
        var examId = e.parameter.id || "";
        if (!examId) {
          return jsonResponse({ success: false, error: "Parameter 'id' diperlukan" });
        }
        return handleGetExam(examId);

      default:
        return jsonResponse({ success: false, error: "Action tidak dikenali: " + action });
    }

  } catch (err) {
    return jsonResponse({ success: false, error: "Error pada doGet: " + err.message });
  }
}

/**
 * Menangani semua request POST.
 * Body dikirim sebagai JSON string (Content-Type: text/plain).
 *
 * Supported actions:
 *   - saveExam     : Simpan/update ujian (admin)
 *   - submitExam   : Kirim jawaban siswa
 *   - deleteExam   : Hapus ujian (admin)
 */
function doPost(e) {
  try {
    // Pastikan spreadsheet sudah di-setup
    setupSpreadsheet();

    // Parse body JSON dari text/plain
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ success: false, error: "Body request kosong" });
    }

    var body;
    try {
      body = JSON.parse(e.postData.contents);
    } catch (parseErr) {
      return jsonResponse({ success: false, error: "Format JSON tidak valid: " + parseErr.message });
    }

    var action = body.action || "";

    switch (action) {

      case "saveExam":
        return handleSaveExam(body);

      case "submitExam":
        return handleSubmitExam(body);

      case "deleteExam":
        return handleDeleteExam(body);

      case "getSubmissions":
        return handleGetSubmissions(body);

      case "saveGrade":
        return handleSaveGrade(body);

      case "getExamAdmin":
        return handleGetExamAdmin(body);

      default:
        return jsonResponse({ success: false, error: "Action tidak dikenali: " + action });
    }

  } catch (err) {
    return jsonResponse({ success: false, error: "Error pada doPost: " + err.message });
  }
}


// ============================================================
//  HANDLER: GET SCHEDULE
// ============================================================

/**
 * Mengambil semua jadwal ujian dari sheet Schedule.
 * Menghitung status (locked/open/closed) berdasarkan waktu sekarang.
 */
function handleGetSchedule() {
  var sheet = getOrCreateSheet("Schedule", [
    "id", "subject", "kelas", "date", "startTime", "endTime",
    "duration", "totalQuestions", "questionsJson", "answersJson"
  ]);

  var data = sheet.getDataRange().getValues();
  var schedule = [];

  // Baris pertama = header, mulai dari baris ke-2
  for (var i = 1; i < data.length; i++) {
    var row = data[i];

    // Lewati baris kosong
    if (!row[0]) continue;

    var dateStr = formatSheetDate(row[3]);
    var startStr = formatSheetTime(row[4]);
    var endStr = formatSheetTime(row[5]);

    var status = getExamStatus(
      dateStr,
      startStr,
      endStr
    );

    schedule.push({
      id: String(row[0]),
      subject: String(row[1]),
      kelas: String(row[2]),
      date: dateStr,
      startTime: startStr,
      endTime: endStr,
      duration: Number(row[6]),
      totalQuestions: Number(row[7]),
      status: status
    });
  }

  return jsonResponse({ success: true, schedule: schedule });
}


// ============================================================
//  HANDLER: GET EXAM
// ============================================================

/**
 * Mengambil data ujian berdasarkan ID.
 * Soal dikembalikan TANPA kunci jawaban.
 * Hanya bisa diakses jika status ujian = "open".
 */
function handleGetExam(examId) {
  var sheet = getOrCreateSheet("Schedule", [
    "id", "subject", "kelas", "date", "startTime", "endTime",
    "duration", "totalQuestions", "questionsJson", "answersJson"
  ]);

  var data = sheet.getDataRange().getValues();
  var examRow = null;

  // Cari ujian berdasarkan ID (kolom pertama)
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === examId) {
      examRow = data[i];
      break;
    }
  }

  if (!examRow) {
    return jsonResponse({ success: false, error: "Ujian tidak ditemukan: " + examId });
  }

  // Cek status ujian
  var status = getExamStatus(
    formatSheetDate(examRow[3]),
    formatSheetTime(examRow[4]),
    formatSheetTime(examRow[5])
  );

  if (status === "locked") {
    return jsonResponse({ success: false, error: "Ujian belum dibuka" });
  }

  if (status === "closed") {
    return jsonResponse({ success: false, error: "Ujian sudah ditutup" });
  }

  // Parse soal dari JSON
  var questions;
  try {
    questions = JSON.parse(examRow[8]); // questionsJson
  } catch (parseErr) {
    return jsonResponse({ success: false, error: "Data soal rusak/tidak valid" });
  }

  // Hapus kunci jawaban dari soal yang dikirim ke siswa
  var cleanQuestions = {
    instructions: questions.instructions || null,
    pg: [],
    isian: [],
    uraian: []
  };

  // PG: kirim tanpa field 'answer'
  if (questions.pg && Array.isArray(questions.pg)) {
    for (var p = 0; p < questions.pg.length; p++) {
      cleanQuestions.pg.push({
        num: questions.pg[p].num,
        text: questions.pg[p].text,
        options: questions.pg[p].options,
        image: questions.pg[p].image || ""
      });
    }
  }

  // Isian: kirim tanpa field 'answer'
  if (questions.isian && Array.isArray(questions.isian)) {
    for (var s = 0; s < questions.isian.length; s++) {
      cleanQuestions.isian.push({
        num: questions.isian[s].num,
        text: questions.isian[s].text,
        image: questions.isian[s].image || ""
      });
    }
  }

  // Uraian: kirim tanpa field 'answer'
  if (questions.uraian && Array.isArray(questions.uraian)) {
    for (var u = 0; u < questions.uraian.length; u++) {
      cleanQuestions.uraian.push({
        num: questions.uraian[u].num,
        text: questions.uraian[u].text,
        image: questions.uraian[u].image || ""
      });
    }
  }

  return jsonResponse({
    success: true,
    exam: {
      id: String(examRow[0]),
      subject: String(examRow[1]),
      kelas: String(examRow[2]),
      duration: Number(examRow[6]),
      endTime: formatSheetTime(examRow[5]),
      questions: cleanQuestions
    }
  });
}


// ============================================================
//  HANDLER: SAVE EXAM (Admin)
// ============================================================

/**
 * Menyimpan ujian baru atau update ujian yang sudah ada.
 * Memerlukan password admin untuk otorisasi.
 *
 * Data yang disimpan:
 *   - Metadata ujian (subject, kelas, jadwal, durasi)
 *   - Soal (questionsJson) & kunci jawaban (answersJson) terpisah
 */
function handleSaveExam(body) {
  // Validasi password admin
  var config = getConfig();
  if (body.password !== config.adminPassword) {
    return jsonResponse({ success: false, error: "Password admin salah" });
  }

  // Validasi field wajib
  var requiredFields = ["subject", "kelas", "duration", "date", "startTime", "endTime", "questions"];
  for (var f = 0; f < requiredFields.length; f++) {
    if (!body[requiredFields[f]]) {
      return jsonResponse({ success: false, error: "Field '" + requiredFields[f] + "' diperlukan" });
    }
  }

  // Generate ID ujian: SUBJECT_DATE
  var subjectClean = String(body.subject).toUpperCase().replace(/\s+/g, "-");
  var examId = subjectClean + "_" + body.date;

  var questions = body.questions;

  // Hitung total soal
  var totalQuestions = 0;
  if (questions.pg) totalQuestions += questions.pg.length;
  if (questions.isian) totalQuestions += questions.isian.length;
  if (questions.uraian) totalQuestions += questions.uraian.length;

  // Pisahkan kunci jawaban dari soal
  var answersObj = { pg: [], isian: [], uraian: [] };

  if (questions.pg && Array.isArray(questions.pg)) {
    for (var p = 0; p < questions.pg.length; p++) {
      answersObj.pg.push(questions.pg[p].answer);
    }
  }

  if (questions.isian && Array.isArray(questions.isian)) {
    for (var s = 0; s < questions.isian.length; s++) {
      answersObj.isian.push(questions.isian[s].answer || "");
    }
  }

  if (questions.uraian && Array.isArray(questions.uraian)) {
    for (var u = 0; u < questions.uraian.length; u++) {
      answersObj.uraian.push(questions.uraian[u].answer || "");
    }
  }

  // Siapkan data baris
  var rowData = [
    examId,
    body.subject,
    body.kelas,
    body.date,
    body.startTime,
    body.endTime,
    body.duration,
    totalQuestions,
    JSON.stringify(questions),     // questionsJson (dengan answer untuk grading internal)
    JSON.stringify(answersObj)     // answersJson (kunci jawaban terpisah)
  ];

  var sheet = getOrCreateSheet("Schedule", [
    "id", "subject", "kelas", "date", "startTime", "endTime",
    "duration", "totalQuestions", "questionsJson", "answersJson"
  ]);

  // Cek apakah ujian sudah ada (update) atau baru (append)
  var data = sheet.getDataRange().getValues();
  var existingRow = -1;

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === examId) {
      existingRow = i + 1; // +1 karena getRange 1-indexed
      break;
    }
  }

  if (existingRow > 0) {
    // Update baris yang sudah ada
    sheet.getRange(existingRow, 1, 1, rowData.length).setValues([rowData]);
  } else {
    // Tambah baris baru
    sheet.appendRow(rowData);
  }

  return jsonResponse({ success: true, id: examId });
}


// ============================================================
//  HANDLER: SUBMIT EXAM (Siswa)
// ============================================================

/**
 * Menerima dan memproses jawaban ujian siswa.
 *
 * Proses:
 *   1. Validasi data masuk
 *   2. Cek duplikat (nama + kelas + examId)
 *   3. Auto-grade soal PG
 *   4. Simpan ke sheet Responses_[Subject]
 *   5. Update sheet Rekap
 *   6. Kirim notifikasi email
 */
function handleSubmitExam(body) {
  // Validasi field wajib
  if (!body.examId || !body.nama || !body.kelas || !body.answers) {
    return jsonResponse({ success: false, error: "Field examId, nama, kelas, dan answers diperlukan" });
  }

  // Cari data ujian di Schedule
  var scheduleSheet = getOrCreateSheet("Schedule", [
    "id", "subject", "kelas", "date", "startTime", "endTime",
    "duration", "totalQuestions", "questionsJson", "answersJson"
  ]);

  var scheduleData = scheduleSheet.getDataRange().getValues();
  var examRow = null;

  for (var i = 1; i < scheduleData.length; i++) {
    if (String(scheduleData[i][0]) === body.examId) {
      examRow = scheduleData[i];
      break;
    }
  }

  if (!examRow) {
    return jsonResponse({ success: false, error: "Ujian tidak ditemukan: " + body.examId });
  }

  var subject = String(examRow[1]);

  // Parse kunci jawaban
  var answerKeys;
  try {
    answerKeys = JSON.parse(examRow[9]); // answersJson
  } catch (parseErr) {
    return jsonResponse({ success: false, error: "Data kunci jawaban rusak/tidak valid" });
  }

  // Buat nama sheet response
  var responseSheetName = "Responses_" + subject.replace(/\s+/g, "_");

  var responseSheet = getOrCreateSheet(responseSheetName, [
    "timestamp", "nama", "kelas", "examId",
    "pgCorrect", "pgTotal", "pgPercent", "timeSpent", "allAnswersJson",
    "isianScore", "jawabanIsian", "jawabanUraian"
  ]);

  // Cek duplikat: siswa yang sama sudah mengumpulkan ujian ini
  var responseData = responseSheet.getDataRange().getValues();
  var isDuplicate = false;

  for (var d = 1; d < responseData.length; d++) {
    if (
      String(responseData[d][1]).toLowerCase().trim() === String(body.nama).toLowerCase().trim() &&
      String(responseData[d][2]).toLowerCase().trim() === String(body.kelas).toLowerCase().trim() &&
      String(responseData[d][3]) === body.examId
    ) {
      isDuplicate = true;
      break;
    }
  }

  if (isDuplicate) {
    return jsonResponse({
      success: false,
      error: "Kamu sudah mengumpulkan ujian ini",
      duplicate: true
    });
  }

  // Auto-grade soal PG
  var score = gradeExam(body.answers, answerKeys);

  // Timestamp saat ini (WIB)
  var now = new Date();
  var timestamp = Utilities.formatDate(now, TIMEZONE, "yyyy-MM-dd HH:mm:ss");

  // Format jawaban Isian & Uraian agar mudah dibaca di Sheets
  var isianList = (body.answers && body.answers.isian) ? body.answers.isian : [];
  var uraianList = (body.answers && body.answers.uraian) ? body.answers.uraian : [];
  var isianText = isianList.map(function(v, idx) { return (idx + 1) + ". " + (v || "-"); }).join("\n");
  var uraianText = uraianList.map(function(v, idx) { return (idx + 1) + ". " + (v || "-"); }).join("\n");
  var isianScoreLabel = score.isianTotal > 0 ? (score.isianCorrect + "/" + score.isianTotal + " (" + score.isianPercent + "%)") : "-";

  // Simpan jawaban siswa
  var responseRow = [
    timestamp,
    body.nama,
    body.kelas,
    body.examId,
    score.pgCorrect,
    score.pgTotal,
    score.pgPercent,
    body.timeSpent || 0,
    JSON.stringify(body.answers),
    isianScoreLabel,
    isianText,
    uraianText
  ];

  responseSheet.appendRow(responseRow);

  // Update rekap
  updateRekap(body.examId, subject, body.nama, body.kelas, score, body.timeSpent || 0);

  // Kirim email notifikasi (async, tidak blocking)
  try {
    sendEmailNotification(body.examId, body.nama, body.kelas, score);
  } catch (emailErr) {
    // Email gagal tidak menggagalkan submission
    Logger.log("Gagal kirim email: " + emailErr.message);
  }

  return jsonResponse({
    success: true,
    score: {
      pgCorrect: score.pgCorrect,
      pgTotal: score.pgTotal,
      pgPercent: score.pgPercent,
      isianCorrect: score.isianCorrect,
      isianTotal: score.isianTotal,
      isianPercent: score.isianPercent
    },
    duplicate: false
  });
}


// ============================================================
//  HANDLER: DELETE EXAM (Admin)
// ============================================================

/**
 * Menghapus ujian dari Schedule berdasarkan ID.
 * Memerlukan password admin.
 */
function handleGetExamAdmin(body) {
  var config = getConfig();
  if (body.password !== config.adminPassword) {
    return jsonResponse({ success: false, error: "Password admin salah" });
  }
  if (!body.id) {
    return jsonResponse({ success: false, error: "Field 'id' diperlukan" });
  }

  var sheet = getOrCreateSheet("Schedule", [
    "id", "subject", "kelas", "date", "startTime", "endTime",
    "duration", "totalQuestions", "questionsJson", "answersJson"
  ]);
  var data = sheet.getDataRange().getValues();
  var examRow = null;

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === body.id) {
      examRow = data[i];
      break;
    }
  }
  if (!examRow) {
    return jsonResponse({ success: false, error: "Ujian tidak ditemukan: " + body.id });
  }

  var questions = {};
  var answerKeys = {};
  try { questions = JSON.parse(examRow[8]); } catch (e) {}
  try { answerKeys = JSON.parse(examRow[9]); } catch (e) {}

  return jsonResponse({
    success: true,
    exam: {
      id: String(examRow[0]),
      subject: String(examRow[1]),
      kelas: String(examRow[2]),
      date: formatSheetDate(examRow[3]),
      startTime: formatSheetTime(examRow[4]),
      endTime: formatSheetTime(examRow[5]),
      duration: Number(examRow[6]),
      totalQuestions: Number(examRow[7]),
      questions: questions,
      answerKeys: answerKeys
    }
  });
}

function handleDeleteExam(body) {
  // Validasi password admin
  var config = getConfig();
  if (body.password !== config.adminPassword) {
    return jsonResponse({ success: false, error: "Password admin salah" });
  }

  if (!body.id) {
    return jsonResponse({ success: false, error: "Field 'id' diperlukan" });
  }

  var sheet = getOrCreateSheet("Schedule", [
    "id", "subject", "kelas", "date", "startTime", "endTime",
    "duration", "totalQuestions", "questionsJson", "answersJson"
  ]);

  var data = sheet.getDataRange().getValues();
  var deletedRow = -1;

  // Cari baris berdasarkan ID
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === body.id) {
      deletedRow = i + 1; // 1-indexed
      break;
    }
  }

  if (deletedRow < 0) {
    return jsonResponse({ success: false, error: "Ujian tidak ditemukan: " + body.id });
  }

  // Hapus baris
  sheet.deleteRow(deletedRow);

  return jsonResponse({ success: true });
}


// ============================================================
//  HANDLER: GET SUBMISSIONS (Admin - Koreksi Jawaban)
// ============================================================

function handleGetSubmissions(body) {
  var config = getConfig();
  if (body.password !== config.adminPassword) {
    return jsonResponse({ success: false, error: "Password admin salah" });
  }
  if (!body.examId) {
    return jsonResponse({ success: false, error: "Field 'examId' diperlukan" });
  }

  var schedSheet = getOrCreateSheet("Schedule", [
    "id", "subject", "kelas", "date", "startTime", "endTime",
    "duration", "totalQuestions", "questionsJson", "answersJson"
  ]);
  var schedData = schedSheet.getDataRange().getValues();
  var examRow = null;

  for (var i = 1; i < schedData.length; i++) {
    if (String(schedData[i][0]) === body.examId) {
      examRow = schedData[i];
      break;
    }
  }
  if (!examRow) {
    return jsonResponse({ success: false, error: "Ujian tidak ditemukan: " + body.examId });
  }

  var subject = String(examRow[1]);
  var questions = {};
  var answerKeys = {};
  try { questions = JSON.parse(examRow[8]); } catch (e) {}
  try { answerKeys = JSON.parse(examRow[9]); } catch (e) {}

  var responseSheetName = "Responses_" + subject.replace(/\s+/g, "_");
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var respSheet = ss.getSheetByName(responseSheetName);

  if (!respSheet) {
    return jsonResponse({
      success: true,
      exam: { id: body.examId, subject: subject, kelas: String(examRow[2]), questions: questions, answerKeys: answerKeys },
      submissions: []
    });
  }

  var data = respSheet.getDataRange().getValues();
  var submissions = [];

  for (var r = 1; r < data.length; r++) {
    var row = data[r];
    if (!row[1]) continue;
    if (String(row[3]) !== body.examId) continue;

    var parsedAns = { pg: [], isian: [], uraian: [] };
    try { parsedAns = JSON.parse(row[8]); } catch (e) {}

    var ts = row[0] instanceof Date
      ? Utilities.formatDate(row[0], TIMEZONE, "yyyy-MM-dd HH:mm:ss")
      : String(row[0]);

    var detailKoreksi = null;
    if (row.length > 16 && row[16]) {
      try { detailKoreksi = JSON.parse(row[16]); } catch (e) {}
    }

    submissions.push({
      rowIndex: r + 1,
      timestamp: ts,
      nama: String(row[1]),
      kelas: String(row[2]),
      pgCorrect: Number(row[4] || 0),
      pgTotal: Number(row[5] || 0),
      pgPercent: Number(row[6] || 0),
      timeSpent: Number(row[7] || 0),
      answers: parsedAns,
      isianScore: row.length > 9 ? String(row[9] || "") : "",
      manualIsianScore: row.length > 12 ? String(row[12] || "") : "",
      manualUraianScore: row.length > 13 ? String(row[13] || "") : "",
      nilaiAkhir: row.length > 14 ? String(row[14] || "") : "",
      catatanGuru: row.length > 15 ? String(row[15] || "") : "",
      detailKoreksi: detailKoreksi
    });
  }

  return jsonResponse({
    success: true,
    exam: { id: body.examId, subject: subject, kelas: String(examRow[2]), questions: questions, answerKeys: answerKeys },
    submissions: submissions
  });
}


// ============================================================
//  HANDLER: SAVE GRADE (Admin - Simpan Nilai Koreksi)
// ============================================================

function handleSaveGrade(body) {
  var config = getConfig();
  if (body.password !== config.adminPassword) {
    return jsonResponse({ success: false, error: "Password admin salah" });
  }
  if (!body.examId || !body.rowIndex) {
    return jsonResponse({ success: false, error: "Field 'examId' dan 'rowIndex' diperlukan" });
  }

  var schedSheet = getOrCreateSheet("Schedule", [
    "id", "subject", "kelas", "date", "startTime", "endTime",
    "duration", "totalQuestions", "questionsJson", "answersJson"
  ]);
  var schedData = schedSheet.getDataRange().getValues();
  var subject = "";
  for (var i = 1; i < schedData.length; i++) {
    if (String(schedData[i][0]) === body.examId) {
      subject = String(schedData[i][1]);
      break;
    }
  }
  if (!subject) {
    return jsonResponse({ success: false, error: "Ujian tidak ditemukan" });
  }

  var responseSheetName = "Responses_" + subject.replace(/\s+/g, "_");
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var respSheet = ss.getSheetByName(responseSheetName);
  if (!respSheet) {
    return jsonResponse({ success: false, error: "Sheet jawaban tidak ditemukan" });
  }

  // Pastikan header kolom penilaian ada di kolom 13-17 (M-Q)
  var headerRange = respSheet.getRange(1, 1, 1, 17);
  var headers = headerRange.getValues()[0];
  if (!headers[9]) respSheet.getRange(1, 10).setValue("isianScore");
  if (!headers[10]) respSheet.getRange(1, 11).setValue("jawabanIsian");
  if (!headers[11]) respSheet.getRange(1, 12).setValue("jawabanUraian");
  respSheet.getRange(1, 13).setValue("nilaiIsianGuru");
  respSheet.getRange(1, 14).setValue("nilaiUraianGuru");
  respSheet.getRange(1, 15).setValue("nilaiAkhir");
  respSheet.getRange(1, 16).setValue("catatanGuru");
  respSheet.getRange(1, 17).setValue("detailKoreksi");

  var rIdx = Number(body.rowIndex);
  respSheet.getRange(rIdx, 13).setValue(body.manualIsianScore !== undefined ? body.manualIsianScore : "");
  respSheet.getRange(rIdx, 14).setValue(body.manualUraianScore !== undefined ? body.manualUraianScore : "");
  respSheet.getRange(rIdx, 15).setValue(body.nilaiAkhir !== undefined ? body.nilaiAkhir : "");
  respSheet.getRange(rIdx, 16).setValue(body.catatanGuru || "");
  respSheet.getRange(rIdx, 17).setValue(body.detailKoreksi ? JSON.stringify(body.detailKoreksi) : "");

  return jsonResponse({ success: true });
}


// ============================================================
//  GRADING: Penilaian Otomatis PG
// ============================================================

/**
 * Menilai jawaban PG siswa dengan membandingkan indeks jawaban.
 *
 * @param {Object} studentAnswers - Jawaban siswa { pg: [0, 1, 2, ...], ... }
 * @param {Object} answerKeys     - Kunci jawaban { pg: [0, 2, 1, ...], ... }
 * @returns {Object} { pgCorrect, pgTotal, pgPercent }
 */
function gradeExam(studentAnswers, answerKeys) {
  var pgCorrect = 0;
  var pgTotal = 0;

  var studentPg = (studentAnswers && studentAnswers.pg) ? studentAnswers.pg : [];
  var keyPg = (answerKeys && answerKeys.pg) ? answerKeys.pg : [];

  pgTotal = keyPg.length;

  for (var i = 0; i < pgTotal; i++) {
    var studentAns = (i < studentPg.length) ? studentPg[i] : -1;
    var correctAns = keyPg[i];

    if (studentAns !== -1 && studentAns !== null && studentAns !== undefined) {
      if (Number(studentAns) === Number(correctAns)) {
        pgCorrect++;
      }
    }
  }

  var pgPercent = pgTotal > 0 ? Math.round((pgCorrect / pgTotal) * 100) : 0;

  // Auto-grade Isian (hanya yang memiliki kunci jawaban)
  var isianCorrect = 0;
  var isianTotal = 0;
  var studentIsian = (studentAnswers && studentAnswers.isian) ? studentAnswers.isian : [];
  var keyIsian = (answerKeys && answerKeys.isian) ? answerKeys.isian : [];

  var norm = function(s) {
    return String(s || "").toLowerCase().replace(/\s+/g, " ").trim();
  };

  for (var j = 0; j < keyIsian.length; j++) {
    var rawKey = String(keyIsian[j] || "").trim();
    if (!rawKey) continue;
    isianTotal++;

    var sAns = norm(j < studentIsian.length ? studentIsian[j] : "");
    if (!sAns) continue;

    // Pisahkan alternatif jawaban dengan "/" atau "|"
    var variants = rawKey.split(/[\/\|]/).map(norm).filter(Boolean);
    var matched = false;
    for (var v = 0; v < variants.length; v++) {
      if (sAns === variants[v]) {
        matched = true;
        break;
      }
    }
    if (matched) isianCorrect++;
  }

  var isianPercent = isianTotal > 0 ? Math.round((isianCorrect / isianTotal) * 100) : 0;

  return {
    pgCorrect: pgCorrect,
    pgTotal: pgTotal,
    pgPercent: pgPercent,
    isianCorrect: isianCorrect,
    isianTotal: isianTotal,
    isianPercent: isianPercent
  };
}


// ============================================================
//  STATUS UJIAN: Kalkulasi berdasarkan waktu
// ============================================================

/**
 * Menentukan status ujian berdasarkan waktu sekarang (WIB).
 *
 * Status:
 *   - "locked"  : Belum masuk waktu ujian
 *   - "open"    : Waktu ujian sedang berlangsung (termasuk grace period)
 *   - "closed"  : Waktu ujian sudah lewat (termasuk grace period)
 *
 * Grace period: 15 menit setelah endTime
 *
 * @param {string} date      - Tanggal ujian format "YYYY-MM-DD"
 * @param {string} startTime - Waktu mulai format "HH:MM"
 * @param {string} endTime   - Waktu selesai format "HH:MM"
 * @returns {string} "locked" | "open" | "closed"
 */
function formatSheetDate(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, TIMEZONE, "yyyy-MM-dd");
  }
  return String(val || "").trim();
}

function formatSheetTime(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, TIMEZONE, "HH:mm");
  }
  return String(val || "").trim();
}

function getExamStatus(date, startTime, endTime) {
  try {
    // Waktu sekarang di zona WIB
    var now = new Date();
    var nowStr = Utilities.formatDate(now, TIMEZONE, "yyyy-MM-dd HH:mm");
    var nowParts = nowStr.split(" ");
    var nowDate = nowParts[0];
    var nowTimeParts = nowParts[1].split(":");
    var nowMinutes = parseInt(nowTimeParts[0]) * 60 + parseInt(nowTimeParts[1]);

    // Parse tanggal ujian
    var examDate = String(date).trim();

    // Bandingkan tanggal dulu
    if (nowDate < examDate) {
      return "locked";   // Hari ini belum sampai tanggal ujian
    }

    if (nowDate > examDate) {
      return "closed";   // Tanggal ujian sudah lewat
    }

    // Tanggal sama: bandingkan waktu
    var startParts = String(startTime).trim().split(":");
    var startMinutes = parseInt(startParts[0]) * 60 + parseInt(startParts[1]);

    var endParts = String(endTime).trim().split(":");
    var endMinutes = parseInt(endParts[0]) * 60 + parseInt(endParts[1]);

    // Tambahkan grace period ke endTime
    var endWithGrace = endMinutes + GRACE_PERIOD_MINUTES;

    if (nowMinutes < startMinutes) {
      return "locked";   // Belum masuk waktu mulai
    }

    if (nowMinutes <= endWithGrace) {
      return "open";     // Dalam rentang waktu ujian (termasuk grace period)
    }

    return "closed";     // Sudah lewat endTime + grace period

  } catch (err) {
    Logger.log("Error pada getExamStatus: " + err.message);
    return "closed";     // Default ke closed jika error
  }
}


// ============================================================
//  EMAIL NOTIFICATION
// ============================================================

/**
 * Mengirim notifikasi email ke admin saat siswa mengumpulkan ujian.
 *
 * @param {string} examId - ID ujian
 * @param {string} nama   - Nama siswa
 * @param {string} kelas  - Kelas siswa
 * @param {Object} score  - Hasil penilaian { pgCorrect, pgTotal, pgPercent }
 */
function sendEmailNotification(examId, nama, kelas, score) {
  var config = getConfig();

  if (!config.emailNotify) {
    Logger.log("Email notifikasi tidak dikonfigurasi");
    return;
  }

  var subject = "📝 Hasil Ujian - " + nama + " (" + kelas + ") - " + examId;

  var body = "====================================\n";
  body += "  HASIL UJIAN - " + config.schoolName + "\n";
  body += "====================================\n\n";
  body += "Ujian     : " + examId + "\n";
  body += "Nama      : " + nama + "\n";
  body += "Kelas     : " + kelas + "\n";
  body += "------------------------------------\n";
  body += "NILAI PG:\n";
  body += "  Benar   : " + score.pgCorrect + " dari " + score.pgTotal + " soal\n";
  body += "  Persen  : " + score.pgPercent + "%\n";
  body += "------------------------------------\n";
  body += "Waktu     : " + Utilities.formatDate(new Date(), TIMEZONE, "dd/MM/yyyy HH:mm:ss") + " WIB\n\n";
  body += "Catatan: Soal isian dan uraian perlu dinilai manual oleh guru.\n";
  body += "====================================\n";

  MailApp.sendEmail({
    to: config.emailNotify,
    subject: subject,
    body: body
  });
}


// ============================================================
//  REKAP: Ringkasan Lintas Mata Pelajaran
// ============================================================

/**
 * Memperbarui sheet Rekap setiap kali ada submission baru.
 * Menambahkan baris baru dengan ringkasan hasil siswa.
 *
 * @param {string} examId    - ID ujian
 * @param {string} subject   - Mata pelajaran
 * @param {string} nama      - Nama siswa
 * @param {string} kelas     - Kelas siswa
 * @param {Object} score     - Hasil penilaian
 * @param {number} timeSpent - Waktu pengerjaan (detik)
 */
function updateRekap(examId, subject, nama, kelas, score, timeSpent) {
  var rekapSheet = getOrCreateSheet("Rekap", [
    "timestamp", "examId", "subject", "nama", "kelas",
    "pgCorrect", "pgTotal", "pgPercent", "timeSpent"
  ]);

  var timestamp = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd HH:mm:ss");

  rekapSheet.appendRow([
    timestamp,
    examId,
    subject,
    nama,
    kelas,
    score.pgCorrect,
    score.pgTotal,
    score.pgPercent,
    timeSpent
  ]);
}


// ============================================================
//  HELPER: Sheet Management
// ============================================================

/**
 * Mengambil atau membuat sheet baru jika belum ada.
 * Jika sheet baru dibuat, baris pertama diisi dengan header.
 *
 * @param {string}   name    - Nama sheet
 * @param {string[]} headers - Array nama kolom untuk header
 * @returns {Sheet} Object sheet Google Sheets
 */
function getOrCreateSheet(name, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(name);

  if (!sheet) {
    // Buat sheet baru
    sheet = ss.insertSheet(name);

    // Tulis header di baris pertama
    if (headers && headers.length > 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

      // Format header: bold & freeze baris pertama
      sheet.getRange(1, 1, 1, headers.length)
        .setFontWeight("bold")
        .setBackground("#4A90D9")
        .setFontColor("#FFFFFF");

      sheet.setFrozenRows(1);
    }
  }

  return sheet;
}


// ============================================================
//  HELPER: Config Management
// ============================================================

/**
 * Mengambil konfigurasi dari sheet Config.
 * Jika belum ada, membuat sheet dengan nilai default.
 *
 * @returns {Object} { schoolName, adminPassword, emailNotify }
 */
function getConfig() {
  var sheet = getOrCreateSheet("Config", ["schoolName", "adminPassword", "emailNotify"]);
  var data = sheet.getDataRange().getValues();

  if (data.length < 2) {
    // Belum ada data, isi dengan default
    sheet.getRange(2, 1, 1, 3).setValues([[
      DEFAULT_CONFIG.schoolName,
      DEFAULT_CONFIG.adminPassword,
      DEFAULT_CONFIG.emailNotify
    ]]);

    return {
      schoolName: DEFAULT_CONFIG.schoolName,
      adminPassword: DEFAULT_CONFIG.adminPassword,
      emailNotify: DEFAULT_CONFIG.emailNotify
    };
  }

  return {
    schoolName: String(data[1][0]) || DEFAULT_CONFIG.schoolName,
    adminPassword: String(data[1][1]) || DEFAULT_CONFIG.adminPassword,
    emailNotify: String(data[1][2]) || DEFAULT_CONFIG.emailNotify
  };
}


// ============================================================
//  HELPER: JSON Response
// ============================================================

/**
 * Membuat response JSON yang sesuai format Apps Script Web App.
 *
 * @param {Object} data - Object yang akan di-serialize ke JSON
 * @returns {TextOutput} ContentService TextOutput dengan MIME JSON
 */
function jsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}


// ============================================================
//  SETUP & INITIALIZATION
// ============================================================

/**
 * Inisialisasi semua sheet yang diperlukan.
 * Dipanggil otomatis saat pertama kali API diakses.
 * Aman dipanggil berulang kali (idempotent).
 */
function setupSpreadsheet() {
  // Sheet Config
  var configSheet = getOrCreateSheet("Config", ["schoolName", "adminPassword", "emailNotify"]);
  var configData = configSheet.getDataRange().getValues();
  if (configData.length < 2) {
    configSheet.getRange(2, 1, 1, 3).setValues([[
      DEFAULT_CONFIG.schoolName,
      DEFAULT_CONFIG.adminPassword,
      DEFAULT_CONFIG.emailNotify
    ]]);
  }

  // Sheet Schedule
  getOrCreateSheet("Schedule", [
    "id", "subject", "kelas", "date", "startTime", "endTime",
    "duration", "totalQuestions", "questionsJson", "answersJson"
  ]);

  // Sheet Rekap
  getOrCreateSheet("Rekap", [
    "timestamp", "examId", "subject", "nama", "kelas",
    "pgCorrect", "pgTotal", "pgPercent", "timeSpent"
  ]);
}


// ============================================================
//  CUSTOM MENU (Google Sheets UI)
// ============================================================

/**
 * Menambahkan menu kustom di Google Sheets saat spreadsheet dibuka.
 * Menu ini memudahkan guru untuk mengelola platform ujian.
 */
function onOpen() {
  var ui = SpreadsheetApp.getUi();

  ui.createMenu("📝 Platform Ujian")
    .addItem("🔧 Setup Spreadsheet", "setupSpreadsheet")
    .addItem("📊 Lihat Rekap", "navigateToRekap")
    .addSeparator()
    .addItem("📋 Lihat Jadwal", "navigateToSchedule")
    .addItem("⚙️ Lihat Config", "navigateToConfig")
    .addSeparator()
    .addItem("ℹ️ Info Platform", "showInfo")
    .addToUi();
}

/**
 * Navigasi ke sheet Rekap.
 */
function navigateToRekap() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Rekap");
  if (sheet) {
    ss.setActiveSheet(sheet);
  } else {
    SpreadsheetApp.getUi().alert("Sheet Rekap belum ada. Jalankan Setup Spreadsheet terlebih dahulu.");
  }
}

/**
 * Navigasi ke sheet Schedule.
 */
function navigateToSchedule() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Schedule");
  if (sheet) {
    ss.setActiveSheet(sheet);
  } else {
    SpreadsheetApp.getUi().alert("Sheet Schedule belum ada. Jalankan Setup Spreadsheet terlebih dahulu.");
  }
}

/**
 * Navigasi ke sheet Config.
 */
function navigateToConfig() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Config");
  if (sheet) {
    ss.setActiveSheet(sheet);
  } else {
    SpreadsheetApp.getUi().alert("Sheet Config belum ada. Jalankan Setup Spreadsheet terlebih dahulu.");
  }
}

/**
 * Menampilkan dialog info tentang platform ujian.
 */
function showInfo() {
  var config = getConfig();
  var html = HtmlService.createHtmlOutput(
    '<div style="font-family: Arial, sans-serif; padding: 10px;">' +
    '<h2 style="color: #4A90D9;">📝 Platform Ujian Online</h2>' +
    '<p><strong>Sekolah:</strong> ' + config.schoolName + '</p>' +
    '<p><strong>Email Notifikasi:</strong> ' + config.emailNotify + '</p>' +
    '<hr>' +
    '<h3>Panduan Singkat:</h3>' +
    '<ol>' +
    '<li>Pastikan sheet <b>Config</b>, <b>Schedule</b>, dan <b>Rekap</b> sudah ada</li>' +
    '<li>Deploy sebagai Web App (Execute as: Me, Access: Anyone)</li>' +
    '<li>Gunakan URL deployment sebagai API_URL di frontend</li>' +
    '<li>Kelola ujian melalui API endpoint atau langsung di spreadsheet</li>' +
    '</ol>' +
    '<hr>' +
    '<p style="color: #888; font-size: 12px;">Platform Ujian v1.0 — ' + config.schoolName + '</p>' +
    '</div>'
  )
  .setWidth(450)
  .setHeight(380);

  SpreadsheetApp.getUi().showModalDialog(html, "Info Platform Ujian");
}
