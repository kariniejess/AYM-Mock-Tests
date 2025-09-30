/***********************************
 *  AYM Mock Tests - Backend
 *  Updated with Telemetry Logging
 ***********************************/

// === CONFIG ===
const DB_ID = "1C1PK-qBQVT3LSA9ADKSgHjU2Jt-DdzlrBO4nL7Q3vVg"; // Replace with your Google Sheet ID
const SHEETS = {
  CONFIG: "Config",
  EXAMS: "Exams",
  QUESTIONS: "Questions",
  ATTEMPTS: "Attempts",
  RESPONSES: "Responses",
  TELEMETRY: "Telemetry",
  HISTORY: "Student History"
};

// Throttling: attempts per exam per email per rolling 24h
var AYM_MAX_ATTEMPTS_PER_DAY = 4;

// How many questions per attempt if your Exams sheet doesn’t specify
var AYM_DEFAULT_QUESTION_COUNT = 40;

// === START ATTEMPT (with per-day throttle) ===
function startAttempt(examId, student) {
  // Retake throttle (per day per exam per email)
  const maxPerDay = AYM_getConfigInt_("MAX_ATTEMPTS_PER_DAY", 3); // set in Config if you like
  const usedToday = AYM_countAttemptsToday_(student.email, examId);
  if (usedToday >= maxPerDay) {
    // Tell the client we’re blocked
    return { blocked: true, reason: `Limit reached: ${maxPerDay} attempt(s) today for ${examId}.` };
  }

  // Create attempt row
  const attemptsSheet = _sheet(SHEETS.ATTEMPTS);
  const header = attemptsSheet.getDataRange().getValues()[0];

  const attemptId = _uuid();
  const startTime = _now();
  const exam = getExam(examId, student.email).exam;
  const duration = Number(exam.durationMins) || 30;
  const deadline = new Date(startTime.getTime() + duration * 60000);

  const row = {
    attemptId,
    examId,
    studentEmail: student.email,
    name: student.name,
    phone: student.phone,
    classLevel: student.classLevel,
    paper: student.paper,
    startTime,
    deadline,
    status: "in_progress",
    score: "",
    flagsJSON: "{}"
  };

  attemptsSheet.appendRow(header.map(h => row[h] !== undefined ? row[h] : ""));
  return { attemptId, startTime: startTime.getTime(), deadline: deadline.getTime(), maxPerDay, usedToday };
}


// === UTILITIES ===
function _sheet(name) {
  return SpreadsheetApp.openById(DB_ID).getSheetByName(name);
}
function _now() { return new Date(); }
function _uuid() { return Utilities.getUuid(); }
function _parseJSON(str) { try { return JSON.parse(str); } catch(e){ return null; } }
function _stringify(obj) { return JSON.stringify(obj); }

// === MAIN ENTRY (serves HTML) ===
function doGet(e) {
  const t = HtmlService.createTemplateFromFile("Index");
  t.examId = (e && e.parameter && e.parameter.examId) || "";
  return t.evaluate().setTitle("AYM Mock Tests");
}

// === GET EXAM DETAILS + QUESTIONS ===
function getExam(examId, studentEmail) {
  const exams = _sheet(SHEETS.EXAMS).getDataRange().getValues();
  const qSheet = _sheet(SHEETS.QUESTIONS).getDataRange().getValues();

  const examHeader = exams[0];
  const examRow = exams.find((r, i) => i>0 && r[examHeader.indexOf("examId")] === examId);
  if (!examRow) throw new Error("Exam not found");

  const exam = {};
  examHeader.forEach((h, i) => exam[h] = examRow[i]);

  // Filter questions for exam
  const qHeader = qSheet[0];
  let questions = qSheet
    .slice(1)
    .filter(r => r[qHeader.indexOf("examId")] === examId)
    .map(r => {
      let q = {};
      qHeader.forEach((h,i)=> q[h] = r[i]);
      q.options = _parseJSON(q.optionsJSON || "[]");
      q.answer = _parseJSON(q.answerJSON || "null");
      return q;
    });

  return { exam, questions, serverTime: _now().getTime() };
}

// Utility: Deterministic RNG (for stable shuffles from seed)
function AYM_rng_(seedStr) {
  // xmur3 + mulberry32 (deterministic small RNG)
  function xmur3(str){ for(var i=0,h=1779033703^str.length;i<str.length;i++) h=Math.imul(h^str.charCodeAt(i),3432918353),h=h<<13|h>>>19; return function(){ h=Math.imul(h^h>>>16,2246822507); h=Math.imul(h^h>>>13,3266489909); return (h^h>>>16)>>>0; } }
  function mulberry32(a){ return function(){ var t = a += 0x6D2B79F5; t = Math.imul(t ^ t >>> 15, t | 1); t ^= t + Math.imul(t ^ t >>> 7, t | 61); return ((t ^ t >>> 14) >>> 0) / 4294967296; } }
  var seed = xmur3(String(seedStr))();
  return mulberry32(seed);
}
function AYM_shuffle_(arr, seedStr) {
  const r = AYM_rng_(seedStr);
  const a = arr.slice();
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(r() * (i + 1));
    [a[i], a[j]] = [a[j], a[i]];
  }
  return a;
}

// === START ATTEMPT ===
function startAttempt(examId, student) {
  const attemptsSheet = _sheet(SHEETS.ATTEMPTS);
  const header = attemptsSheet.getDataRange().getValues()[0];

  const attemptId = _uuid();
  const startTime = _now();

  // Get exam (duration/title); fall back to defaults so we don't crash
  const examObj = (function(){
    try { return getExam(examId, student.email).exam; } catch(e) { return {}; }
  })();

  const duration = Number(examObj.durationMins) || 30;
  const deadline = new Date(startTime.getTime() + duration*60000);

  const row = {
    attemptId,
    examId,
    studentEmail: student.email || "",
    name: student.name || "",
    phone: student.phone || "",
    classLevel: student.classLevel || "",
    paper: student.paper || "",
    startTime,
    deadline,
    status: "in_progress",
    score: "",
    flagsJSON: "{}"
  };

  attemptsSheet.appendRow(header.map(h => row[h] !== undefined ? row[h] : ""));
  return { attemptId, startTime: startTime.getTime(), deadline: deadline.getTime() };
}

function getExam(examId, email) {
  // Exams
  const exSh = _sheet(SHEETS.EXAMS);
  const exVals = exSh.getDataRange().getValues();
  const exHead = exVals[0];
  const exIdIdx = exHead.indexOf("examId");
  const exRow = exVals.find(r => r[exIdIdx] === examId);
  if (!exRow) throw new Error("Exam not found: " + examId);

  const exam = {};
  exHead.forEach((h,i)=> exam[h] = exRow[i]);
  if (!exam.title) exam.title = examId; // fallback

  // Questions
  const qSh = _sheet(SHEETS.QUESTIONS);
  const qVals = qSh.getDataRange().getValues();
  const qHead = qVals[0];

  const idx = {
    examId: qHead.indexOf("examId"),
    qId: qHead.indexOf("qId"),
    type: qHead.indexOf("type"),
    prompt: qHead.indexOf("prompt"),
    optionsJSON: qHead.indexOf("optionsJSON"),
    answerJSON: qHead.indexOf("answerJSON")
  };

  const rows = qVals.slice(1).filter(r => r[idx.examId] === examId);

  const questions = rows.map(r => {
    let options = [];
    try { options = JSON.parse(r[idx.optionsJSON] || "[]"); } catch(_){}
    return {
      qId: r[idx.qId],
      type: r[idx.type],
      prompt: r[idx.prompt],
      options: options,
      answerJSON: r[idx.answerJSON] || ""
    };
  });

  return { exam, questions };
}


// === SAVE PROGRESS ===
function saveProgress(attemptId, answers) {
  const responsesSheet = _sheet(SHEETS.RESPONSES);
  const header = responsesSheet.getDataRange().getValues()[0];
  const ts = _now();

  Object.keys(answers).forEach(qId => {
    const row = {
      attemptId,
      qId,
      answerJSON: _stringify(answers[qId]),
      correct: "",
      savedAt: ts
    };
    responsesSheet.appendRow(header.map(h => row[h] !== undefined ? row[h] : ""));
  });

  return { ok: true, ts: ts.getTime() };
}

// === SUBMIT ATTEMPT (deadline guard, selected-set aware, PDF/email, persist link) ===
function submitAttempt(attemptId, answersJSON) {
  const atSh = _sheet(SHEETS.ATTEMPTS);
  const atVals = atSh.getDataRange().getValues();
  const header = atVals[0];

  const idIdx       = header.indexOf("attemptId");
  const exIdx       = header.indexOf("examId");
  const emailIdx    = header.indexOf("studentEmail");
  const nameIdx     = header.indexOf("name");
  const phoneIdx    = header.indexOf("phone");
  const classIdx    = header.indexOf("classLevel");
  const paperIdx    = header.indexOf("paper");
  const startIdx    = header.indexOf("startTime");
  const deadlineIdx = header.indexOf("deadline");
  const statusIdx   = header.indexOf("status");
  const flagsIdx    = header.indexOf("flagsJSON");
  const scoreIdx    = header.indexOf("score");              // optional
  const selSetIdx   = header.indexOf("selectedQIdsJSON");   // optional

  const rowIndex = atVals.findIndex(r => r[idIdx] === attemptId);
  if (rowIndex === -1) throw new Error("Attempt not found");

  const row = atVals[rowIndex];
  const examId = row[exIdx];

  // --- Enforce deadline & mark status/flags ---
  try {
    const now = new Date();
    const deadline = deadlineIdx >= 0 ? new Date(row[deadlineIdx]) : null;
    let flags = safeParseJson_(flagsIdx >= 0 ? row[flagsIdx] : "{}") || {};
    if (!flags.submittedAt) flags.submittedAt = now.toISOString();

    if (deadline && now > deadline) {
      flags.lateSubmit = true;
      if (statusIdx >= 0) atSh.getRange(rowIndex + 1, statusIdx + 1).setValue("submitted_late");
    } else {
      if (statusIdx >= 0) atSh.getRange(rowIndex + 1, statusIdx + 1).setValue("submitted");
    }
    if (flagsIdx >= 0) atSh.getRange(rowIndex + 1, flagsIdx + 1).setValue(JSON.stringify(flags));
  } catch (e) {}

  // --- Load question set (prefer stored selection/order) ---
  const qSh = _sheet(SHEETS.QUESTIONS);
  const qVals = qSh.getDataRange().getValues();
  const qh = qVals[0];
  const qExamIdx = qh.indexOf("examId");
  const qIdIdx   = qh.indexOf("qId");
  const typeIdx  = qh.indexOf("type");
  const ansIdx   = qh.indexOf("answerJSON");

  let qRows = qVals.slice(1).filter(r => r[qExamIdx] === examId);
  const selSetJSON = selSetIdx >= 0 ? (row[selSetIdx] || "[]") : "[]";
  const selectedIds = safeParseJson_(selSetJSON);
  if (Array.isArray(selectedIds) && selectedIds.length > 0) {
    const byId = Object.create(null);
    qRows.forEach(r => { byId[r[qIdIdx]] = r; });
    qRows = selectedIds.map(id => byId[id]).filter(Boolean);
  }

  // --- Grade ---
  const answers = JSON.parse(answersJSON || "{}");
  let correct = 0, incorrect = 0;
  qRows.forEach(r => {
    const qId = r[qIdIdx];
    const type = r[typeIdx];
    const expected = safeParseJson_(r[ansIdx] || null);
    const given = answers[qId];
    const ok = gradeOne(type, expected, given);
    if (ok) correct++; else incorrect++;
  });

  const total = qRows.length;
  const percent = total > 0 ? Math.round((correct / total) * 100) : 0;

  // --- Write score back ---
  const scoreCol = (scoreIdx >= 0 ? scoreIdx : header.length - 1) + 1;
  atSh.getRange(rowIndex + 1, scoreCol).setValue(percent);

  // --- Meta for transcript ---
  const now = new Date();
  const flags = safeParseJson_(flagsIdx >= 0 ? atSh.getRange(rowIndex + 1, flagsIdx + 1).getValue() : "{}") || {};
  const started   = startIdx    >= 0 ? new Date(row[startIdx])    : null;
  const deadline  = deadlineIdx >= 0 ? new Date(row[deadlineIdx]) : null;
  const submitted = flags.submittedAt ? new Date(flags.submittedAt) : now;

  const actualTakenMs  = (started && submitted) ? (submitted - started) : 0;
  const actualTakenStr = AYM_humanDuration_(actualTakenMs);
  const scheduledMins  = (deadline && started) ? Math.round((deadline - started) / 60000) : "";

  const warningsCount = Number(flags.warningsCount || 0);
  const flagsList = Object.keys(flags).filter(k => flags[k] === true || typeof flags[k] === "string");

  const attemptObj = {
    attemptId: row[idIdx],
    examId: examId,
    studentEmail: emailIdx >= 0 ? (row[emailIdx] || "") : "",
    name:        nameIdx  >= 0 ? (row[nameIdx]  || "") : "",
    phone:       phoneIdx >= 0 ? (row[phoneIdx] || "") : "",
    classLevel:  classIdx >= 0 ? (row[classIdx] || "") : "",
    paper:       paperIdx >= 0 ? (row[paperIdx] || "") : "",
    startTime:   startIdx >= 0 ? (row[startIdx] || "") : ""
  };

  const summary = { correct, incorrect, total, percent };
  const meta = {
    scheduledMins,
    startedAt:  started  ? started.toString()  : "",
    deadlineAt: deadline ? deadline.toString() : "",
    submittedAt: submitted.toString(),
    submittedMs: submitted.getTime(),
    actualTaken: actualTakenStr,
    warningsCount,
    flagsList,
    lateSubmit: !!flags.lateSubmit
  };

  // --- Create PDF & email; persist link to sheet ---
  let resultUrl = "";
  try {
    const pdf = AYM_makeResultPdf_(attemptObj, summary, meta);
    resultUrl = pdf && pdf.url ? pdf.url : "";
    try { AYM_writeResultLink_(attemptId, pdf.fileId, pdf.url); } catch (_) {}

    if (attemptObj.studentEmail) {
      const subj = `AYM Mock Tests — Result (${attemptObj.examId})`;
      const body = `Hello ${attemptObj.name || ""},<br><br>Your mock test result is attached.<br><br>
                    Score: <b>${percent}%</b><br>
                    Correct: ${correct} / ${total}<br>
                    Submitted: ${meta.submittedAt}<br><br>
                    Link: <a href="${resultUrl}">${resultUrl}</a><br><br>
                    — AYM Mock Tests`;
      AYM_emailResult_(attemptObj.studentEmail, subj, body, pdf.fileId);
    }
  } catch (e) {
    console.warn("PDF/email step failed:", e);
  }

  return { correct, incorrect, total, percent, resultUrl };
}


/*************** ADMIN: ensure result link columns ****************/
function AYM_ensureAttemptColumns_() {
  const sh = _sheet(SHEETS.ATTEMPTS);
  const header = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];
  const need = ["resultFileId","resultUrl"];
  let added = false;
  need.forEach(col => {
    if (header.indexOf(col) === -1) { header.push(col); added = true; }
  });
  if (added) sh.getRange(1,1,1,header.length).setValues([header]);
}

function AYM_writeResultLink_(attemptId, fileId, url) {
  const sh = _sheet(SHEETS.ATTEMPTS);
  const values = sh.getDataRange().getValues();
  const header = values[0];
  const idIdx = header.indexOf("attemptId");
  let rfIdx = header.indexOf("resultFileId");
  let ruIdx = header.indexOf("resultUrl");
  if (rfIdx === -1 || ruIdx === -1) {
    AYM_ensureAttemptColumns_();
    const head2 = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];
    rfIdx = head2.indexOf("resultFileId");
    ruIdx = head2.indexOf("resultUrl");
  }
  const row = values.findIndex(r => r[idIdx] === attemptId);
  if (row > 0) {
    sh.getRange(row+1, rfIdx+1).setValue(fileId || "");
    sh.getRange(row+1, ruIdx+1).setValue(url || "");
  }
}

/*************** ADMIN: data provider for the sidebar ****************/
function AYM_listAttempts_(opts) {
  opts = opts || {};
  const limit = Math.max(1, Math.min(Number(opts.limit || 100), 500));
  const emailFilter = (opts.email || "").toLowerCase();
  const examFilter  = (opts.examId || "").toLowerCase();

  const sh = _sheet(SHEETS.ATTEMPTS);
  const vals = sh.getDataRange().getValues();
  const h = vals[0];

  const idx = (name) => h.indexOf(name);
  const rows = vals.slice(1).reverse(); // newest first

  const out = [];
  for (const r of rows) {
    const rec = {
      attemptId: r[idx("attemptId")],
      examId:    r[idx("examId")],
      email:     r[idx("studentEmail")],
      name:      r[idx("name")],
      classLevel:r[idx("classLevel")],
      paper:     r[idx("paper")],
      startTime: r[idx("startTime")],
      deadline:  idx("deadline")>-1 ? r[idx("deadline")] : "",
      status:    idx("status")>-1 ? r[idx("status")] : "",
      score:     idx("score")>-1 ? r[idx("score")] : "",
      resultUrl: idx("resultUrl")>-1 ? r[idx("resultUrl")] : ""
    };
    if (emailFilter && String(rec.email).toLowerCase().indexOf(emailFilter) === -1) continue;
    if (examFilter && String(rec.examId).toLowerCase().indexOf(examFilter) === -1) continue;
    out.push(rec);
    if (out.length >= limit) break;
  }
  return out;
}

/*************** ADMIN: open sidebar ****************/
function AYM_openAdmin() {
  AYM_ensureAttemptColumns_();
  const html = HtmlService.createHtmlOutputFromFile("AdminSidebar")
    .setTitle("AYM Admin");
  SpreadsheetApp.getUi().showSidebar(html);
}

/*************** MENU (extend your onOpen) ****************/
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu("AYM Admin")
    .addItem("Open Admin", "AYM_openAdmin")
    .addSeparator()
    .addItem("Import Questions CSV", "AYM_importQuestionsCsvDialog")
    .addSeparator()
    .addItem("Backup QuestionBank (JSON)", "AYM_backupQuestionBank")
    .addItem("Restore QuestionBank (JSON)", "AYM_restoreQuestionBankDialog")
    .addToUi();
}

/*************** BACKUP / RESTORE ****************/
function AYM_backupQuestionBank() {
  const exams = _sheet(SHEETS.EXAMS).getDataRange().getValues();
  const questions = _sheet(SHEETS.QUESTIONS).getDataRange().getValues();
  const payload = JSON.stringify({ exams, questions });
  const blob = Utilities.newBlob(payload, "application/json",
    `AYM_QB_${Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss')}.json`);
  const folder = AYM_getOrCreateFolder_("AYM Backups");
  const file = folder.createFile(blob);
  SpreadsheetApp.getUi().alert("Backup complete", `Saved:\n${file.getName()}`, SpreadsheetApp.getUi().ButtonSet.OK);
}

function AYM_restoreQuestionBankDialog() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.prompt("Restore QuestionBank",
    "Paste the Drive file ID or a sharing URL for a previously created AYM_QB_*.json", ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  try {
    const fileId = AYM_extractFileId(resp.getResponseText().trim());
    AYM_restoreQuestionBank(fileId);
    ui.alert("Restore complete", "Exams & Questions replaced from backup.", ui.ButtonSet.OK);
  } catch(e) {
    ui.alert("Restore failed", String(e), ui.ButtonSet.OK);
  }
}

function AYM_restoreQuestionBank(fileId) {
  const file = DriveApp.getFileById(fileId);
  const obj = JSON.parse(file.getBlob().getDataAsString("UTF-8"));
  if (!obj || !obj.exams || !obj.questions) throw new Error("Invalid backup JSON");
  const exSh = _sheet(SHEETS.EXAMS);
  const qSh  = _sheet(SHEETS.QUESTIONS);
  exSh.clearContents(); qSh.clearContents();
  exSh.getRange(1,1,obj.exams.length,obj.exams[0].length).setValues(obj.exams);
  qSh.getRange(1,1,obj.questions.length,obj.questions[0].length).setValues(obj.questions);
}

/***** ON-DEMAND GENERATOR (used by the “Generate PDF” button) *****/
// Generate a result PDF after submit, using the attempt row + provided summary.
// Returns the PDF URL (and emails it to the student). Also writes result link into Attempts.
function generatePdfForAttempt(attemptId, summary) {
  const atSh = _sheet(SHEETS.ATTEMPTS);
  const atVals = atSh.getDataRange().getValues();
  const head = atVals[0];
  const rowIndex = atVals.findIndex(r => r[head.indexOf("attemptId")] === attemptId);
  if (rowIndex === -1) throw new Error("Attempt not found");

  const row = atVals[rowIndex];

  // Attempt object (meta)
  const attemptObj = {
    attemptId: row[head.indexOf("attemptId")],
    examId: row[head.indexOf("examId")],
    studentEmail: (head.indexOf("studentEmail") >= 0 ? (row[head.indexOf("studentEmail")] || "") : ""),
    name:        (head.indexOf("name")        >= 0 ? (row[head.indexOf("name")]        || "") : ""),
    phone:       (head.indexOf("phone")       >= 0 ? (row[head.indexOf("phone")]       || "") : ""),
    classLevel:  (head.indexOf("classLevel")  >= 0 ? (row[head.indexOf("classLevel")]  || "") : ""),
    paper:       (head.indexOf("paper")       >= 0 ? (row[head.indexOf("paper")]       || "") : ""),
    startTime:   (head.indexOf("startTime")   >= 0 ? (row[head.indexOf("startTime")]   || "") : "")
  };

  // Flags + timing meta
  const now = new Date();
  const flagsIdx   = head.indexOf("flagsJSON");
  const startIdx   = head.indexOf("startTime");
  const deadlineIdx= head.indexOf("deadline");

  const flags = (flagsIdx >= 0 ? safeParseJson_(row[flagsIdx]) : {}) || {};
  if (!flags.submittedAt) flags.submittedAt = now.toISOString(); // ensure present

  const started   = startIdx    >= 0 ? new Date(row[startIdx])    : null;
  const deadline  = deadlineIdx >= 0 ? new Date(row[deadlineIdx]) : null;
  const submitted = new Date(flags.submittedAt);

  const actualTakenMs  = (started && submitted) ? (submitted - started) : 0;
  const actualTakenStr = AYM_humanDuration_(actualTakenMs);
  const scheduledMins  = (deadline && started) ? Math.round((deadline - started) / 60000) : "";

  const meta = {
    scheduledMins,
    startedAt:  started  ? started.toString()  : "-",
    deadlineAt: deadline ? deadline.toString() : "-",
    submittedAt: submitted.toString(),
    submittedMs: submitted.getTime(),
    actualTaken: actualTakenStr,
    warningsCount: Number(flags.warningsCount || 0),
    flagsList: Object.keys(flags).filter(k => flags[k] === true || typeof flags[k] === "string"),
    lateSubmit: !!flags.lateSubmit
  };

  // Create PDF (true PDF) + (best-effort) email
  const pdf = AYM_makeResultPdf_(attemptObj, summary, meta);

  // Persist link to Attempts sheet
  try { AYM_writeResultLink_(attemptId, pdf.fileId, pdf.url); } catch (_) {}

  if (attemptObj.studentEmail) {
    const subj = `AYM Mock Tests — Result (${attemptObj.examId})`;
    const body = `Hello ${attemptObj.name || ""},<br><br>Your mock test result is attached.<br><br>
                  Score: <b>${summary.percent}%</b><br>
                  Correct: ${summary.correct} / ${summary.total}<br>
                  Submitted: ${meta.submittedAt}<br><br>
                  Link: <a href="${pdf.url}">${pdf.url}</a><br><br>
                  — AYM Mock Tests`;
    try { AYM_emailResult_(attemptObj.studentEmail, subj, body, pdf.fileId); } catch(e) {}
  }

  return pdf.url;
}

// Retake/day throttle + minor helpers
// --- CONFIG helpers (reads from Config sheet: key | value) ---
function AYM_getConfig_(key, defVal) {
  try {
    const sh = _sheet(SHEETS.CONFIG || "Config");
    const vals = sh.getDataRange().getValues();
    const h = vals[0]; const kIdx = h.indexOf("key"); const vIdx = h.indexOf("value");
    if (kIdx === -1 || vIdx === -1) return defVal;
    for (let i = 1; i < vals.length; i++) {
      if (String(vals[i][kIdx]).trim() === key) return vals[i][vIdx];
    }
  } catch(_) {}
  return defVal;
}
function AYM_getConfigInt_(key, defVal) {
  const v = Number(AYM_getConfig_(key, defVal));
  return Number.isFinite(v) ? v : defVal;
}

// --- Count attempts for a student for an exam "today" (script timezone) ---
function AYM_countAttemptsToday_(email, examId) {
  const tz = Session.getScriptTimeZone();
  const todayStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
  const sh = _sheet(SHEETS.ATTEMPTS);
  const vals = sh.getDataRange().getValues();
  const h = vals[0];
  const eIdx = h.indexOf("studentEmail");
  const xIdx = h.indexOf("examId");
  const sIdx = h.indexOf("startTime");

  let n = 0;
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    if (String(r[eIdx]).toLowerCase() !== String(email).toLowerCase()) continue;
    if (String(r[xIdx]) !== String(examId)) continue;
    const d = r[sIdx] instanceof Date ? r[sIdx] : new Date(r[sIdx]);
    const dStr = Utilities.formatDate(d, tz, "yyyy-MM-dd");
    if (dStr === todayStr) n++;
  }
  return n;
}



// Safe JSON parse
function safeParseJson_(s) { try { return JSON.parse(s); } catch(_) { return s === "[]" ? [] : (s === "{}" ? {} : null); }}


// Small safe JSON parser to avoid throwing
function safeParseJson_(s) {
  try { return JSON.parse(s); } catch(_) { return s === "[]" ? [] : (s === "{}" ? {} : null); }
}



// GradeOne
function gradeOne(type, expected, given) {
  try {
    switch (String(type || "").toLowerCase()) {
      case "mcq": {
        // compare as strings; unanswered -> false
        if (given === undefined || given === null) return false;
        return String(given) === String(expected);
      }
      case "multi_mcq": {
        const a = Array.isArray(given) ? given.map(String).sort() : [];
        const b = Array.isArray(expected) ? expected.map(String).sort() : [];
        return JSON.stringify(a) === JSON.stringify(b);
      }
      case "short_ans": {
        const g = (typeof given === "string") ? given.trim().toLowerCase() : "";
        const e = String(expected || "").trim().toLowerCase();
        // empty answer -> incorrect, no crash
        if (!g) return false;
        return g === e;
      }
      case "matching":
      case "dragdrop": {
        if (!expected || typeof expected !== "object") return false;
        if (!given || typeof given !== "object") return false;
        const keys = Object.keys(expected);
        // must match all keys exactly
        return keys.every(k => String(given[k]) === String(expected[k]));
      }
      case "pbq": {
        // For now, PBQs are not auto-graded: return false (will appear as incorrect in summary).
        // (Later we can support rubric-based partial scoring.)
        return false;
      }
      default:
        return false;
    }
  } catch (e) {
    // Never crash grading; treat as incorrect instead
    return false;
  }
}


// === LOG EVENT (Proctoring + Telemetry) ===
function logEvent(attemptId, event, meta) {
  const telemetrySheet = _sheet(SHEETS.TELEMETRY);
  const header = telemetrySheet.getDataRange().getValues()[0];
  const ts = _now();

  const row = {
    attemptId,
    event,
    ts,
    metaJSON: _stringify(meta || {})
  };

  telemetrySheet.appendRow(header.map(h => row[h] !== undefined ? row[h] : ""));
  return { ok: true };
}


/**************
 * AYM Admin - CSV Import & Validation
 **************/

// Canonical CSV header
const AYM_CSV_HEADER = [
  "qId","examId","classLevel","paper","type","prompt","optionsJSON","answerJSON","difficulty"
];
const AYM_ALLOWED_TYPES = new Set(["mcq","multi_mcq","short_ans","matching","dragdrop","pbq"]);
const AYM_QBANK_FOLDER_NAME = "AYM QuestionBank";

// UI prompt to import
function AYM_importQuestionsCsvDialog() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.prompt(
    "Import Questions CSV",
    "Paste the Drive file ID or the sharing URL of your CSV:",
    ui.ButtonSet.OK_CANCEL
  );
  if (resp.getSelectedButton() !== ui.Button.OK) return;

  const input = resp.getResponseText().trim();
  try {
    const fileId = AYM_extractFileId(input);
    const report = AYM_importQuestionsCsv(fileId);
    ui.alert("Import Complete", report.summary, ui.ButtonSet.OK);
  } catch (err) {
    // ❌ was: ui.alert("Import Failed", String(err));
    ui.alert("Import Failed", String(err), ui.ButtonSet.OK); // ✅ fix
  }
}


// Safe parser fallback
function AYM_tryParseCsv(text) {
  // Normalize BOM + newlines + curly quotes
  if (text && text.charCodeAt(0) === 0xFEFF) text = text.slice(1);
  text = String(text || "")
    .replace(/\r\n/g, "\n")
    .replace(/\r/g, "\n")
    .replace(/[“”]/g, '"')
    .replace(/[‘’]/g, "'");

  // Detect delimiter among comma, semicolon, or tab
  const firstLines = text.split("\n").slice(0, 5).join("\n");
  const count = (s, ch) => (s.match(new RegExp("\\" + ch, "g")) || []).length;
  const cand = [
    { d: ",",  n: count(firstLines, ",")  },
    { d: ";",  n: count(firstLines, ";")  },
    { d: "\t", n: count(firstLines, "\t") }
  ].sort((a,b)=>b.n-a.n);
  const delim = cand[0].n > 0 ? cand[0].d : ",";

  // Try built-in when comma, else fall back to tolerant parser
  if (delim === ",") {
    try { return Utilities.parseCsv(text); } catch(e) { /* fall through */ }
  }

  // Tolerant parser supporting chosen delimiter + quotes + newlines in fields
  const rows = [];
  let row = [], field = "", inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (ch === '"') {
      if (inQuotes && text[i+1] === '"') { field += '"'; i++; }  // escaped quote
      else { inQuotes = !inQuotes; }
    } else if (ch === delim && !inQuotes) {
      row.push(field); field = "";
    } else if (ch === '\n' && !inQuotes) {
      row.push(field); rows.push(row); row = []; field = "";
    } else {
      field += ch;
    }
  }
  row.push(field); rows.push(row);

  // Trim trailing empty line
  if (rows.length && rows[rows.length-1].length === 1 && rows[rows.length-1][0] === "") {
    rows.pop();
  }
  return rows;
}


// Core import Helper
function AYM_readRowsFromFile(fileId) {
  const file = DriveApp.getFileById(fileId);
  const mime = file.getMimeType();

  // Google Sheet → read directly
  if (mime === MimeType.GOOGLE_SHEETS || mime === "application/vnd.google-apps.spreadsheet") {
    const ss = SpreadsheetApp.openById(fileId);
    const sh = ss.getSheets()[0];
    return sh.getDataRange().getDisplayValues();
  }

  // XLSX → convert to Sheet, then read
  if (mime === "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet") {
    const tempSheetId = AYM_convertXlsxToSheet_(fileId);
    const ss = SpreadsheetApp.openById(tempSheetId);
    const sh = ss.getSheets()[0];
    const rows = sh.getDataRange().getDisplayValues();
    // Optional: clean up the temp converted file
    // DriveApp.getFileById(tempSheetId).setTrashed(true);
    return rows;
  }

  // CSV or text → parse
  const csv = file.getBlob().getDataAsString("UTF-8");
  return AYM_tryParseCsv(csv);
}



// Import XLsx to Google Sheet Fixer
function AYM_convertXlsxToSheet_(fileId) {
  // Converts an .xlsx file in Drive into a temporary Google Sheet and returns its new fileId.
  const file = DriveApp.getFileById(fileId);
  const resource = {
    title: file.getName(),
    mimeType: MimeType.GOOGLE_SHEETS,
    parents: [{ id: file.getParents().hasNext() ? file.getParents().next().getId() : DriveApp.getRootFolder().getId() }]
  };
  const blob = file.getBlob();
  const newFile = Drive.Files.insert(resource, blob);
  return newFile.id;
}


// Core import (validates + appends + versions file)
function AYM_importQuestionsCsv(fileId) {
  const file = DriveApp.getFileById(fileId);
  const rows = AYM_readRowsFromFile(fileId);

  if (!rows || rows.length < 2) throw new Error("CSV empty or header only.");

  // === Flexible header handling (trim, case-insensitive, any order) ===
  const rawHeader = rows[0].map(h => String(h || "").trim());
  const normHeader = rawHeader.map(h => h.toLowerCase());
  const expected = AYM_CSV_HEADER;
  const expectedLower = expected.map(h => h.toLowerCase());

  // Build header name -> column index map
  const headerMap = {};
  normHeader.forEach((h, i) => { headerMap[h] = i; });

  // Ensure all required columns exist
  const missing = expectedLower.filter(h => headerMap[h] === undefined);
  if (missing.length) {
    throw new Error("Header mismatch. Missing columns: " + missing.join(", ") +
                    "\nExpected: " + AYM_CSV_HEADER.join(","));
  }

  // Build valid examId set
  const examsSheet = _sheet(SHEETS.EXAMS);
  const examsVals = examsSheet.getDataRange().getValues();
  const examIdIdx = examsVals[0].indexOf("examId");
  const validExamIds = new Set(examsVals.slice(1)
    .map(r => String(r[examIdIdx]).trim())
    .filter(Boolean));

  // Questions sheet context
  const qSheet = _sheet(SHEETS.QUESTIONS);
  const qVals  = qSheet.getDataRange().getValues();
  const qHeader = qVals[0];
  const qIdIdx = qHeader.indexOf("qId");

  // Existing qIds + next numeric
  const existingIds = new Set(qVals.slice(1)
    .map(r => String(r[qIdIdx]).trim())
    .filter(Boolean));
  let nextNum = 1;
  existingIds.forEach(id => {
    const m = id.match(/^Q(\d{3,})$/i);
    if (m) nextNum = Math.max(nextNum, parseInt(m[1], 10) + 1);
  });

  let ok = 0, fixedIds = 0;
  const errors = [];
  const toAppend = [];

  // Process data rows
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];

    // Map by header name using headerMap (tolerant to column order)
    const rec = {};
    AYM_CSV_HEADER.forEach(key => {
      const idx = headerMap[key.toLowerCase()];
      rec[key] = (idx !== undefined) ? (row[idx] || "") : "";
    });

    // Required + type checks
    if (!rec.examId) errors.push(`Row ${i+1}: examId missing`);
    if (!rec.classLevel) errors.push(`Row ${i+1}: classLevel missing`);
    if (!rec.paper) errors.push(`Row ${i+1}: paper missing`);
    if (!rec.type || !AYM_ALLOWED_TYPES.has(rec.type)) {
      errors.push(`Row ${i+1}: invalid type "${rec.type}"`);
    }
    if (!validExamIds.has(rec.examId)) {
      errors.push(`Row ${i+1}: examId "${rec.examId}" not found in Exams`);
    }

    // JSON validation
    try { JSON.parse(rec.optionsJSON || "[]"); } catch(e){ errors.push(`Row ${i+1}: optionsJSON invalid JSON`); }
    try { JSON.parse(rec.answerJSON  || "null"); } catch(e){ errors.push(`Row ${i+1}: answerJSON invalid JSON`); }

    // Skip if any error recorded for this row
    if (errors.length && errors[errors.length - 1].startsWith(`Row ${i+1}:`)) continue;

    // Ensure unique qId (auto-fix)
    let qId = (rec.qId || "").trim();
    if (!qId || existingIds.has(qId)) {
      qId = "Q" + String(nextNum).padStart(3, "0");
      nextNum++; fixedIds++;
    }
    existingIds.add(qId);

    // Build append row in Questions sheet column order
    const out = [];
    qHeader.forEach(h => {
      if (h === "qId") out.push(qId);
      else if (rec.hasOwnProperty(h)) out.push(rec[h]);
      else out.push("");
    });
    toAppend.push(out);
    ok++;
  }

  if (errors.length) {
    throw new Error(`Validation failed:\n- ${errors.slice(0,20).join("\n- ")}\n(Found ${errors.length} issues)`);
  }
  if (!toAppend.length) throw new Error("Nothing to append after validation.");

  // Append batch
  qSheet.getRange(qSheet.getLastRow()+1, 1, toAppend.length, qHeader.length).setValues(toAppend);

  // Versioning: rename + move to AYM QuestionBank
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd_HHmm");
  // Use first appended row's examId for the name if available
  const firstExamId = toAppend[0][qHeader.indexOf("examId")] || "EXAM";
  const rename = `${stamp}_Exam-${firstExamId}_IMPORTED.csv`;
  try { file.setName(rename); } catch(e) {}
  try {
    const folder = AYM_ensureQuestionBankFolder();
    folder.addFile(file);
  } catch(e) {}

  return {
    ok: true,
    summary: `Imported ${ok} rows.\nAuto-fixed qId on ${fixedIds} row(s).\nFile renamed to: ${rename}\nStored in folder: ${AYM_QBANK_FOLDER_NAME}`
  };
}

// Loads attemptId (so order matches the set we stored)
function getExamForAttempt(attemptId) {
  // Find attempt
  const aSh = _sheet(SHEETS.ATTEMPTS);
  const aVals = aSh.getDataRange().getValues();
  const aHead = aVals[0];
  const aIdx = aVals.findIndex(r => r[aHead.indexOf("attemptId")] === attemptId);
  if (aIdx === -1) throw new Error("Attempt not found");
  const examId = aVals[aIdx][aHead.indexOf("examId")];
  const selectedQIdsJSON = aVals[aIdx][aHead.indexOf("selectedQIdsJSON")] || "[]";
  let selected = [];
  try { selected = JSON.parse(selectedQIdsJSON) || []; } catch(_){}

  // Exam meta
  const exRes = getExam(examId, aVals[aIdx][aHead.indexOf("studentEmail")] || "");
  const exam = exRes.exam || {};

  // Build question objects in the stored order
  const qSh = _sheet(SHEETS.QUESTIONS);
  const qVals = qSh.getDataRange().getValues();
  const qHead = qVals[0];
  const idx = {
    examId: qHead.indexOf("examId"),
    qId: qHead.indexOf("qId"),
    type: qHead.indexOf("type"),
    prompt: qHead.indexOf("prompt"),
    optionsJSON: qHead.indexOf("optionsJSON"),
    answerJSON: qHead.indexOf("answerJSON")
  };

  const byId = Object.create(null);
  qVals.slice(1).forEach(r => {
    if (r[idx.examId] !== examId) return;
    byId[r[idx.qId]] = {
      qId: r[idx.qId],
      type: r[idx.type],
      prompt: r[idx.prompt],
      options: (function(){ try { return JSON.parse(r[idx.optionsJSON] || "[]"); } catch(_){ return []; } })(),
      answerJSON: r[idx.answerJSON] || ""
    };
  });

  const questions = selected.map(id => byId[id]).filter(Boolean);
  return { exam, questions };
}

// Validate current Questions sheet (JSON/schema)
function AYM_validateQuestionsSheet() {
  const sh = _sheet(SHEETS.QUESTIONS);
  const vals = sh.getDataRange().getValues();
  const header = vals[0];
  const req = new Set(AYM_CSV_HEADER);
  const missing = AYM_CSV_HEADER.filter(h => header.indexOf(h) === -1);
  if (missing.length) throw new Error("Questions sheet missing columns: " + missing.join(", "));

  const optsIdx = header.indexOf("optionsJSON");
  const ansIdx = header.indexOf("answerJSON");
  const typeIdx = header.indexOf("type");
  let err = 0;

  for (let r = 1; r < vals.length; r++) {
    const t = String(vals[r][typeIdx]).trim();
    if (!AYM_ALLOWED_TYPES.has(t)) { err++; }
    try { JSON.parse(vals[r][optsIdx] || "[]"); } catch(e){ err++; }
    try { JSON.parse(vals[r][ansIdx] || "null"); } catch(e){ err++; }
  }

  SpreadsheetApp.getUi().alert(`Validation complete.\nRows checked: ${vals.length-1}\nIssues found: ${err}`);
}

// Helpers
function AYM_extractFileId(input) {
  const m1 = input.match(/[-\w]{25,}/);
  if (m1) return m1[0];
  const m2 = input.match(/\/d\/([-\w]{25,})/);
  if (m2) return m2[1];
  throw new Error("Could not extract a Drive file ID from input.");
}
function AYM_ensureQuestionBankFolder() {
  const it = DriveApp.getFoldersByName(AYM_QBANK_FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(AYM_QBANK_FOLDER_NAME);
}

// PDF + email helpers
function AYM_getOrCreateFolder_(name) {
  const it = DriveApp.getFoldersByName(name);
  return it.hasNext() ? it.next() : DriveApp.createFolder(name);
}

// HTML builder (richer transcript)
// Build transcript HTML (null-safe)
function AYM_buildSummaryHtml_(attempt, summary, meta) {
  const m = meta || {};
  const safe = x => String(x == null ? "" : x);
  const yesno = b => b ? "Yes" : "No";

  const scheduledMins = (m.scheduledMins != null && m.scheduledMins !== "") ? m.scheduledMins : "-";
  const startedAt     = safe(m.startedAt || "-");
  const deadlineAt    = safe(m.deadlineAt || "-");
  const submittedAt   = safe(m.submittedAt || "-");
  const actualTaken   = safe(m.actualTaken || "-");
  const lateSubmit    = !!m.lateSubmit;
  const warningsCount = Number(m.warningsCount || 0);
  const flagsList     = Array.isArray(m.flagsList) ? m.flagsList : [];

  return `
  <html>
    <head>
      <meta charset="utf-8">
      <style>
        body { font-family: Arial, sans-serif; color:#111; }
        .card { border:1px solid #ddd; border-radius:12px; padding:16px; margin:16px auto; max-width:720px; }
        h1 { margin:0 0 12px 0; } h2 { margin:0 0 10px 0; }
        .grid { display:grid; grid-template-columns: 200px 1fr; gap:6px 14px; }
        .label { color:#555; }
        .badge { display:inline-block; background:#eef4ff; color:#124; padding:2px 10px; border-radius:999px; font-weight:600; }
        .muted { color:#777; font-size:12px; }
      </style>
    </head>
    <body>
      <div class="card">
        <h1>AYM Mock Tests — Result</h1>
        <div class="grid">
          <div class="label">Candidate</div><div>${safe(attempt.name)}</div>
          <div class="label">Email</div><div>${safe(attempt.studentEmail)}</div>
          <div class="label">Class Level</div><div>${safe(attempt.classLevel)}</div>
          <div class="label">Paper</div><div>${safe(attempt.paper)}</div>
          <div class="label">Exam ID</div><div>${safe(attempt.examId)}</div>
          <div class="label">Attempt ID</div><div>${safe(attempt.attemptId)}</div>
        </div>
      </div>

      <div class="card">
        <h2>Timing</h2>
        <div class="grid">
          <div class="label">Scheduled Duration</div><div>${scheduledMins} min</div>
          <div class="label">Started</div><div>${startedAt}</div>
          <div class="label">Deadline</div><div>${deadlineAt}</div>
          <div class="label">Submitted</div><div>${submittedAt}</div>
          <div class="label">Actual Time Taken</div><div>${actualTaken}</div>
          <div class="label">Submitted Late?</div><div>${yesno(lateSubmit)}</div>
        </div>
      </div>

      <div class="card">
        <h2>Score Summary</h2>
        <div class="grid">
          <div class="label">Correct</div><div>${safe(summary.correct)}</div>
          <div class="label">Incorrect</div><div>${safe(summary.incorrect)}</div>
          <div class="label">Total</div><div>${safe(summary.total)}</div>
          <div class="label">Score</div><div><span class="badge">${safe(summary.percent)}%</span></div>
        </div>
      </div>

      <div class="card">
        <h2>Proctoring</h2>
        <div class="grid">
          <div class="label">Fullscreen/Tab Violations</div><div>${warningsCount}</div>
          <div class="label">Flags</div><div>${flagsList.length ? flagsList.join(", ") : "None"}</div>
        </div>
        <p class="muted">Note: For question bank integrity, per-question details are intentionally not included.</p>
      </div>
    </body>
  </html>`;
}


// HTML→PDF conversion + better filename
function AYM_sanitizeFilePart_(s) {
  return String(s || "").trim().replace(/\s+/g, "-").replace(/[^A-Za-z0-9._-]/g, "");
}

function AYM_fmtDateTime_(d) {
  const p = n => String(n).padStart(2, "0");
  return `${d.getFullYear()}-${p(d.getMonth()+1)}-${p(d.getDate())}_${p(d.getHours())}${p(d.getMinutes())}`;
}

// TRUE PDF (no raw HTML) + useful filename
function AYM_makeResultPdf_(attemptRow, summary, meta) {
  const m = meta || {};
  const submittedMs = m.submittedMs || Date.now();

  // 1) Build transcript HTML
  const html = AYM_buildSummaryHtml_(attemptRow, summary, m);

  // 2) Convert HTML -> PDF (this is the critical bit; do NOT just rename blob)
  const htmlBlob = Utilities.newBlob(html, "text/html", "result.html");
  const pdfBlob  = htmlBlob.getAs(MimeType.PDF);

  // 3) Friendly filename: AYM_Name_EXAMID_YYYY-MM-DD_HHMM_XXpct.pdf
  const base = [
    "AYM",
    AYM_sanitizeFilePart_(attemptRow.name || "Candidate"),
    AYM_sanitizeFilePart_(attemptRow.examId || "EXAM"),
    AYM_fmtDateTime_(new Date(submittedMs)),
    `${typeof summary.percent === "number" ? summary.percent : 0}pct`
  ].join("_") + ".pdf";
  pdfBlob.setName(base);

  // 4) Save in "AYM Results"
  const file = AYM_getOrCreateFolder_("AYM Results").createFile(pdfBlob);
  return { fileId: file.getId(), url: file.getUrl(), name: base };
}

function AYM_fetchAttemptRow_(attemptId) {
  const sh = _sheet(SHEETS.ATTEMPTS);
  const vals = sh.getDataRange().getValues();
  const head = vals[0];
  const idx = vals.findIndex(r => r[head.indexOf("attemptId")] === attemptId);
  if (idx === -1) throw new Error("Attempt not found");
  const row = {};
  head.forEach((h,i)=> row[h] = vals[idx][i]);
  return { row, head, rowIndex: idx };
}

function AYM_humanDuration_(ms) {
  if (!ms || ms < 0) return "-";
  const s = Math.floor(ms/1000), m = Math.floor(s/60), h = Math.floor(m/60);
  const mm = m % 60, ss = s % 60;
  return h ? `${h}h ${mm}m ${ss}s` : `${mm}m ${ss}s`;
}


// Email with attachment
function AYM_emailResult_(toEmail, subject, body, pdfFileId) {
  try {
    const file = DriveApp.getFileById(pdfFileId);
    MailApp.sendEmail({ to: toEmail, subject, htmlBody: body, attachments: [file.getBlob()] });
  } catch(e) { console.warn("Email send failed:", e); }
}

