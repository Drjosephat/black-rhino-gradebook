/**
 * ============================================================
 * THE RHINO ROAR — DIGITAL HUB, ARCHIVE, BRAIN GYM & KUDOS
 * ============================================================
 */

const RHINO_FOLDER_NAME = "Rhino Roar Weekly Editions";

/**
 * Checks if the logged-in user is Staff OR listed in the Admin-saved Magazine_Editors tab.
 */
function isRhinoEditor_(email) {
  if (!email) return false;
  const clean = email.trim().toLowerCase();
  if (typeof lookupStaff_ === "function" && lookupStaff_(clean)) return true;

  const sheet = getBackendSheet_().getSheetByName("Magazine_Editors");
  if (!sheet || sheet.getLastRow() < 2) return false;

  const emails = sheet.getDataRange().getValues().slice(1)
    .map(row => String(row[0] || "").trim().toLowerCase());
  return emails.includes(clean);
}

/**
 * ADMIN SETTINGS API: Loads all active students + currently assigned Rhino Roar editors.
 */
function getAdminMagazineTeamData() {
  const caller = Session.getActiveUser().getEmail();
  const staff = typeof lookupStaff_ === "function" ? lookupStaff_(caller) : null;
  if (!staff || staff.role !== "Admin") {
    throw new Error("Admins only.");
  }

  const ss = getBackendSheet_();
  let edSheet = ss.getSheetByName("Magazine_Editors");
  if (!edSheet) {
    edSheet = ss.insertSheet("Magazine_Editors");
    edSheet.appendRow(["Student_Email", "Student_Name", "Class_Name", "Added_By", "Updated_At"]);
    edSheet.getRange(1, 1, 1, 5).setFontWeight("bold");
    edSheet.setFrozenRows(1);
  }

  const selectedEmails = new Set(
    edSheet.getDataRange().getValues().slice(1)
      .map(r => String(r[0] || "").trim().toLowerCase())
      .filter(Boolean)
  );

  const stSheet = ss.getSheetByName("Students");
  const stData = stSheet.getDataRange().getValues();
  const headers = stData[0];

  const colAdm    = headers.indexOf("AdmissionNo");
  const colFirst  = headers.indexOf("FirstName");
  const colLast   = headers.indexOf("LastName");
  const colFull   = headers.indexOf("FullName");
  const colClass  = headers.indexOf("ClassName") !== -1 ? headers.indexOf("ClassName") : headers.indexOf("Class");
  const colEmail  = headers.indexOf("StudentEmail") !== -1 ? headers.indexOf("StudentEmail") : headers.indexOf("Email");
  const colStatus = headers.indexOf("Status");

  const students = [];
  for (let i = 1; i < stData.length; i++) {
    const row = stData[i];
    const status = colStatus !== -1 ? String(row[colStatus] || "").trim().toUpperCase() : "ACTIVE";
    if (status && status !== "ACTIVE" && status !== "TRUE") continue;

    const email = colEmail !== -1 ? String(row[colEmail] || "").trim().toLowerCase() : "";
    if (!email) continue;

    const fullName = colFull !== -1 && row[colFull]
      ? String(row[colFull]).trim()
      : (String(row[colFirst] || "").trim() + " " + String(row[colLast] || "").trim()).trim();

    students.push({
      admissionNo: colAdm !== -1 ? String(row[colAdm] || "").trim() : "",
      name: fullName || email,
      className: colClass !== -1 ? String(row[colClass] || "").trim() : "",
      email: email,
      isEditor: selectedEmails.has(email)
    });
  }

  students.sort((a, b) => a.className.localeCompare(b.className, undefined, { numeric: true }) || a.name.localeCompare(b.name));
  return students;
}

/**
 * ADMIN SETTINGS API: Saves the selected student editors list.
 */
function saveAdminMagazineTeam(selectedStudents) {
  const caller = Session.getActiveUser().getEmail();
  const staff = typeof lookupStaff_ === "function" ? lookupStaff_(caller) : null;
  if (!staff || staff.role !== "Admin") {
    throw new Error("Admins only.");
  }

  const ss = getBackendSheet_();
  let edSheet = ss.getSheetByName("Magazine_Editors");
  if (!edSheet) {
    edSheet = ss.insertSheet("Magazine_Editors");
  }

  edSheet.clearContents();
  edSheet.appendRow(["Student_Email", "Student_Name", "Class_Name", "Added_By", "Updated_At"]);
  edSheet.getRange(1, 1, 1, 5).setFontWeight("bold");
  edSheet.setFrozenRows(1);

  const now = new Date();
  (selectedStudents || []).forEach(st => {
    edSheet.appendRow([st.email, st.name, st.className, caller, now]);
  });

  if (typeof logAudit_ === "function") {
    logAudit_(caller, "UPDATE_MAGAZINE_EDITORS", "count=" + (selectedStudents || []).length);
  }
  return { success: true, count: (selectedStudents || []).length };
}

/**
 * 1. ONE-TIME SETUP: Creates required tabs & Drive folder.
 */
function setupRhinoRoarBackend() {
  const ss = getBackendSheet_();

  const tabs = {
    "Magazine_Editors": [
      "Student_Email", "Student_Name", "Class_Name", "Added_By", "Updated_At"
    ],
    "Magazine_Editions": [
      "Edition_ID", "Academic_Year", "Term", "Week_Number", "Publish_Date",
      "Title", "Drive_File_ID", "Preview_URL", "Highlights_JSON",
      "Publishers", "Read_Count", "Reactions_JSON"
    ],
    "Magazine_Polls": [
      "Poll_ID", "Edition_ID", "Question", "Options_JSON", "Votes_JSON", "Status"
    ],
    "Magazine_Poll_Votes": [
      "Vote_ID", "Poll_ID", "User_Email", "Option_Selected", "Timestamp"
    ],
    "Magazine_BrainGym": [
      "Puzzle_ID", "Edition_ID", "Title", "Prompt_Text", "Answer_Key",
      "Unlock_Date", "Winners_JSON", "Attempts_JSON"
    ],
    "Magazine_Submissions": [
      "Submission_ID", "Timestamp", "User_Email", "User_Name",
      "Role", "Category", "Content", "Status"
    ]
  };

  Object.keys(tabs).forEach(tabName => {
    let sheet = ss.getSheetByName(tabName);
    if (!sheet) {
      sheet = ss.insertSheet(tabName);
      sheet.appendRow(tabs[tabName]);
      sheet.getRange(1, 1, 1, tabs[tabName].length).setFontWeight("bold");
      sheet.setFrozenRows(1);
    }
  });

  const folders = DriveApp.getFoldersByName(RHINO_FOLDER_NAME);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(RHINO_FOLDER_NAME);
  Logger.log("Setup complete! Rhino Roar Folder ID: " + folder.getId());
}

/**
 * 2. SEED WEEK 3 POLL & BRAIN GYM (Initial sample)
 */
function seedWeek3SampleInteractive() {
  setupRhinoRoarBackend();
  const ss = getBackendSheet_();
  const pollSheet = ss.getSheetByName("Magazine_Polls");
  const gymSheet = ss.getSheetByName("Magazine_BrainGym");

  if (pollSheet.getLastRow() === 1) {
    const options = [
      "Yes, extra lessons help me improve",
      "No, students need the break to rest",
      "Only before major exams"
    ];
    const votes = {
      "Yes, extra lessons help me improve": 0,
      "No, students need the break to rest": 0,
      "Only before major exams": 0
    };
    pollSheet.appendRow([
      "POLL-2026-W3",
      "RR-2026-W3",
      "Extra Lessons: Do extra lessons help you, or do you need the break?",
      JSON.stringify(options),
      JSON.stringify(votes),
      "OPEN"
    ]);
  }

  if (gymSheet.getLastRow() === 1) {
    const unlockDate = new Date();
    unlockDate.setDate(unlockDate.getDate() + ((1 + 7 - unlockDate.getDay()) % 7 || 7));
    unlockDate.setHours(8, 0, 0, 0);

    gymSheet.appendRow([
      "GYM-2026-W3",
      "RR-2026-W3",
      "The Never-Ending Homework! (Story Scramble)",
      "Name the trick that helped Ruby finish her homework faster!",
      "breaking work into small pieces",
      unlockDate,
      JSON.stringify([]),
      JSON.stringify([])
    ]);
  }
  Logger.log("Week 3 Poll & Brain Gym seeded!");
}

/**
 * 3. AUTOMATED FRIDAY SYNC + AUTO-EXTRACTION OF POLLS & BRAIN GYM QUIZZES
 */
function syncNewMagazineEditions() {
  const ss = getBackendSheet_();
  const sheet = ss.getSheetByName("Magazine_Editions");
  const data = sheet.getDataRange().getValues();
  const existingFileIds = new Set(data.slice(1).map(row => row[6]));

  const folders = DriveApp.getFoldersByName(RHINO_FOLDER_NAME);
  if (!folders.hasNext()) return;

  const files = folders.next().getFilesByType(MimeType.PDF);
  while (files.hasNext()) {
    const file = files.next();
    const fileId = file.getId();
    if (existingFileIds.has(fileId)) continue;

    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    const fileName = file.getName().replace(/\.pdf$/i, "");
    const weekMatch = fileName.match(/Week\s*(\d+)/i);
    const weekNum = weekMatch ? Number(weekMatch[1]) : data.length;
    const editionId = "RR-" + new Date().getFullYear() + "-W" + weekNum + "-" + new Date().getTime().toString().slice(-4);
    const previewUrl = "https://drive.google.com/file/d/" + fileId + "/preview";

    sheet.appendRow([
      editionId,
      "2026",
      "Term 1",
      weekNum,
      new Date(),
      fileName,
      fileId,
      previewUrl,
      JSON.stringify(["School News", "Sports", "Brain Gym"]),
      "Public Speaking Club Editorial Team",
      0,
      JSON.stringify({ "👏": 0, "😂": 0, "🔥": 0 })
    ]);

    // Automatically parse PDF text and create the edition's Poll & Brain Gym questions!
    autoGenerateInteractiveFromPdf_(ss, editionId, fileName, fileId);
  }
}

/**
 * Extracts text from a newly launched PDF (via Drive OCR) and creates
 * the edition's Weekly Debate Poll + Multi-Question Brain Gym automatically.
 */
function autoGenerateInteractiveFromPdf_(ss, editionId, editionTitle, fileId) {
  const pdfText = extractPdfTextViaDrive_(fileId);
  if (!pdfText || pdfText.trim().length < 50) {
    Logger.log("Could not extract enough text from PDF: " + editionTitle);
    return;
  }

  const extracted = extractQuestionsWithGemini_(pdfText, editionTitle) || extractQuestionsFallback_(pdfText, editionTitle);

  // 1. Auto-publish Weekly Poll for this edition
  if (extracted.poll && extracted.poll.question && extracted.poll.options && extracted.poll.options.length >= 2) {
    const pollSheet = ss.getSheetByName("Magazine_Polls");
    const pData = pollSheet.getDataRange().getValues();
    for (let i = 1; i < pData.length; i++) {
      if (pData[i][5] === "OPEN") pollSheet.getRange(i + 1, 6).setValue("CLOSED");
    }

    const votesObj = {};
    extracted.poll.options.forEach(opt => { votesObj[opt] = 0; });

    pollSheet.appendRow([
      "POLL-" + new Date().getTime(),
      editionId,
      extracted.poll.question,
      JSON.stringify(extracted.poll.options),
      JSON.stringify(votesObj),
      "OPEN"
    ]);
  }

  // 2. Auto-publish Brain Gym Quiz / Challenges linked to this editionId
  if (extracted.brainGym && extracted.brainGym.questions && extracted.brainGym.questions.length > 0) {
    const gymSheet = ss.getSheetByName("Magazine_BrainGym");
    const unlockDate = new Date();
    unlockDate.setDate(unlockDate.getDate() + ((1 + 7 - unlockDate.getDay()) % 7 || 7));
    unlockDate.setHours(8, 0, 0, 0);

    const structuredPayload = JSON.stringify({
      isMultiQuestion: true,
      questions: extracted.brainGym.questions
    });

    const combinedAnswers = extracted.brainGym.questions
      .map((item, idx) => `${idx + 1}. ${item.a || "(Open response)"}`)
      .join(" | ");

    gymSheet.appendRow([
      "GYM-" + new Date().getTime(),
      editionId,
      extracted.brainGym.title || (editionTitle + " — Brain Gym"),
      structuredPayload,
      combinedAnswers,
      unlockDate,
      JSON.stringify([]),
      JSON.stringify([])
    ]);
  }
}

/**
 * Uses Drive Advanced Service to convert PDF -> temporary Google Doc -> plain text.
 */
function extractPdfTextViaDrive_(fileId) {
  let tempDocId = null;
  try {
    const blob = DriveApp.getFileById(fileId).getBlob();
    if (typeof Drive !== "undefined" && Drive.Files) {
      if (typeof Drive.Files.create === "function") {
        // Drive API v3
        const res = Drive.Files.create(
          { name: "TMP_OCR_" + fileId, mimeType: MimeType.GOOGLE_DOCS },
          blob,
          { ocrLanguage: "en" }
        );
        tempDocId = res.id;
      } else if (typeof Drive.Files.insert === "function") {
        // Drive API v2
        const res = Drive.Files.insert(
          { title: "TMP_OCR_" + fileId, mimeType: MimeType.GOOGLE_DOCS },
          blob,
          { ocr: true, ocrLanguage: "en" }
        );
        tempDocId = res.id;
      }
    }
    if (!tempDocId) return "";
    return DocumentApp.openById(tempDocId).getBody().getText();
  } catch (e) {
    Logger.log("Drive OCR error: " + e.message);
    return "";
  } finally {
    if (tempDocId) {
      try { DriveApp.getFileById(tempDocId).setTrashed(true); } catch (ignore) {}
    }
  }
}

/**
 * Optional AI Extractor (if GEMINI_API_KEY is stored in Project Settings > Script Properties).
 */
function extractQuestionsWithGemini_(pdfText, editionTitle) {
  const apiKey = PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
  if (!apiKey) return null;

  try {
    const prompt = `You are the interactive quiz generator for the school magazine "${editionTitle}".
Read the magazine text below and return ONLY valid JSON (no markdown fences) with:
1. "poll": One engaging debate question from the magazine with 2 to 3 short voting options.
2. "brainGym": A quiz challenge containing 5 to 8 questions pulled directly from the magazine's quizzes, challenges, and articles, each with a concise factual answer key found in the magazine.

Format:
{
  "poll": {
    "question": "...",
    "options": ["Option 1", "Option 2"]
  },
  "brainGym": {
    "title": "${editionTitle} — Magazine Challenge",
    "questions": [
      { "q": "Question 1 text?", "a": "short expected answer" }
    ]
  }
}

MAGAZINE TEXT:
${pdfText.slice(0, 28000)}`;

    const url = "https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=" + encodeURIComponent(apiKey);
    const res = UrlFetchApp.fetch(url, {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify({
        contents: [{ parts: [{ text: prompt }] }],
        generationConfig: { responseMimeType: "application/json" }
      }),
      muteHttpExceptions: true
    });

    const json = JSON.parse(res.getContentText());
    const rawText = json.candidates[0].content.parts[0].text;
    return JSON.parse(rawText);
  } catch (e) {
    Logger.log("Gemini extraction fallback triggered: " + e.message);
    return null;
  }
}

/**
 * Built-in Rule-Based Extractor (Works with ZERO API keys!)
 * Automatically scans the magazine PDF text for numbered quiz items & Student Take questions.
 */
function extractQuestionsFallback_(pdfText, editionTitle) {
  const lines = pdfText.split(/\r?\n/).map(l => l.trim()).filter(Boolean);
  const questions = [];
  let pollQuestion = "";

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];

    // Capture "THE STUDENT TAKE" or "QUESTION OF THE WEEK" for the Weekly Poll
    if (/^(THE STUDENT TAKE|QUESTION OF THE WEEK|OVER TO YOU)/i.test(line) && lines[i + 1] && !pollQuestion) {
      pollQuestion = lines[i + 1];
      if (lines[i + 2] && lines[i + 2].endsWith("?")) pollQuestion += " " + lines[i + 2];
    }

    // Capture numbered quiz questions (even if wrapped across 2 lines)
    const qStart = line.match(/^(\d{1,2})[\.\)]\s+(.+)$/);
    if (qStart && questions.length < 8) {
      let fullQ = qStart[2];
      if (!fullQ.endsWith("?") && lines[i + 1] && lines[i + 1].endsWith("?")) {
        fullQ += " " + lines[i + 1];
      }
      if (fullQ.endsWith("?")) {
        questions.push({ q: fullQ, a: "" });
      }
    }
  }

  return {
    poll: {
      question: pollQuestion || `What was your favourite story in ${editionTitle}?`,
      options: ["Yes, I agree!", "No, I disagree", "Not sure yet"]
    },
    brainGym: {
      title: `${editionTitle} — Reader Quiz & Challenges`,
      questions: questions.length ? questions : [
        { q: "What was the main front-page story in this edition?", a: "" }
      ]
    }
  };
}

/**
 * 4. PORTAL DATA LOADER
 */
function getRhinoRoarHubData() {
  const ss = getBackendSheet_();
  const userEmail = Session.getActiveUser().getEmail().trim().toLowerCase();
  const canEdit = isRhinoEditor_(userEmail);

  const edSheet = ss.getSheetByName("Magazine_Editions");
  const pollSheet = ss.getSheetByName("Magazine_Polls");
  const voteSheet = ss.getSheetByName("Magazine_Poll_Votes");
  const gymSheet = ss.getSheetByName("Magazine_BrainGym");
  const subSheet = ss.getSheetByName("Magazine_Submissions");

  const editions = edSheet.getDataRange().getValues().slice(1).map(r => ({
    editionId: r[0],
    year: r[1],
    term: r[2],
    week: r[3],
    date: Utilities.formatDate(new Date(r[4]), Session.getScriptTimeZone(), "dd MMM yyyy"),
    title: r[5],
    fileId: r[6],
    previewUrl: r[7],
    tags: JSON.parse(r[8] || "[]"),
    publishers: r[9],
    reads: Number(r[10] || 0),
    reactions: JSON.parse(r[11] || '{"👏":0,"😂":0,"🔥":0}')
  })).reverse();

  const voteRows = voteSheet ? voteSheet.getDataRange().getValues().slice(1) : [];
  const allPolls = pollSheet.getDataRange().getValues().slice(1).map(r => {
    const pid = r[0];
    const foundVote = voteRows.find(v => v[1] === pid && String(v[2]).trim().toLowerCase() === userEmail);
    return {
      pollId: pid,
      editionId: r[1],
      question: r[2],
      options: JSON.parse(r[3] || "[]"),
      votes: JSON.parse(r[4] || "{}"),
      status: r[5],
      userVote: foundVote ? foundVote[3] : null
    };
  }).reverse();

  const activePoll = allPolls.find(p => p.status === "OPEN") || allPolls[0] || null;
  const userPollVote = activePoll ? activePoll.userVote : null;

  const now = new Date();
  const puzzles = gymSheet.getDataRange().getValues().slice(1).map(r => {
    const unlockDate = new Date(r[5]);
    const isUnlocked = now >= unlockDate;
    const winners = JSON.parse(r[6] || "[]");
    const attempts = JSON.parse(r[7] || "[]");
    const myAttempt = attempts.find(a => a.email === userEmail) || null;

    return {
      puzzleId: r[0],
      editionId: r[1],
      title: r[2],
      prompt: r[3],
      answerKey: isUnlocked ? r[4] : null,
      unlockDate: Utilities.formatDate(unlockDate, Session.getScriptTimeZone(), "EEE, dd MMM"),
      winners: winners,
      myAttempt: myAttempt
    };
  }).reverse();

  let submissions = [];
  if (canEdit && subSheet) {
    submissions = subSheet.getDataRange().getValues().slice(1).map((r, idx) => ({
      rowNumber: idx + 2,
      submissionId: r[0],
      date: Utilities.formatDate(new Date(r[1]), Session.getScriptTimeZone(), "dd MMM HH:mm"),
      userName: r[3],
      category: r[5],
      content: r[6],
      status: r[7]
    })).reverse();
  }

  return {
    canEdit: canEdit,
    latest: editions[0] || null,
    archive: editions,
    allPolls: allPolls,
    activePoll: activePoll,
    userPollVote: userPollVote,
    allPuzzles: puzzles,
    activePuzzle: puzzles[0] || null,
    submissions: submissions
  };
}

/**
 * 5. BRAIN GYM ANSWER CHECKER + AUTOMATIC HOUSE KUDOS INTEGRATION
 */
function submitBrainGymAnswer(puzzleId, userAnswer) {
  const email = Session.getActiveUser().getEmail().trim().toLowerCase();
  const cleanAns = String(userAnswer || "").trim();
  if (!cleanAns) throw new Error("Please enter an answer first.");

  const ss = getBackendSheet_();
  const gymSheet = ss.getSheetByName("Magazine_BrainGym");
  const data = gymSheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === puzzleId) {
      const puzzleTitle = data[i][2];
      const rawPrompt = String(data[i][3] || "");
      const expectedKey = String(data[i][4] || "").trim().toLowerCase();
      const winners = JSON.parse(data[i][6] || "[]");
      const attempts = JSON.parse(data[i][7] || "[]");

      if (attempts.some(a => a.email === email)) {
        throw new Error("You have already submitted answers for this edition's Brain Gym!");
      }

      let isCorrect = false;
      let scoreSummary = "";
      let parsedPrompt = null;
      try { parsedPrompt = JSON.parse(rawPrompt); } catch (e) {}

      if (parsedPrompt && parsedPrompt.isMultiQuestion && Array.isArray(parsedPrompt.questions)) {
        const userAnswers = JSON.parse(cleanAns);
        const qs = parsedPrompt.questions;
        let correctCount = 0;

        qs.forEach((item, idx) => {
          const u = String(userAnswers[idx] || "").toLowerCase().replace(/[^a-z0-9\s]/g, "").trim();
          const k = String(item.a || "").toLowerCase().replace(/[^a-z0-9\s]/g, "").trim();
          if (!k) {
            if (u.length >= 4) correctCount++;
          } else {
            const tokens = k.split(/\s+/).filter(w => w.length > 2);
            const hits = tokens.filter(t => u.includes(t));
            if (u === k || (tokens.length > 0 && hits.length >= Math.ceil(tokens.length * 0.5))) {
              correctCount++;
            }
          }
        });

        const passThreshold = Math.ceil(qs.length * 0.6);
        isCorrect = correctCount >= passThreshold;
        scoreSummary = ` (${correctCount}/${qs.length} completed)`;
      } else {
        const normUser = cleanAns.toLowerCase().replace(/[^a-z0-9\s]/g, "");
        const normKey = expectedKey.replace(/[^a-z0-9\s]/g, "");
        const keyTokens = normKey.split(/\s+/).filter(w => w.length > 3);
        const matchedTokens = keyTokens.filter(tok => normUser.includes(tok));
        isCorrect = normUser === normKey ||
          (keyTokens.length > 0 && matchedTokens.length >= Math.ceil(keyTokens.length * 0.6));
      }

      let displayName = email.split("@")[0];
      let houseName = "";
      let admissionNo = "";
      if (typeof lookupStudentByEmail_ === "function") {
        const st = lookupStudentByEmail_(email);
        if (st) {
          displayName = st.fullName || st.name || displayName;
          admissionNo = st.admissionNo || "";
          houseName = st.house || "";
        }
      }

      attempts.push({
        email: email,
        name: displayName,
        answer: parsedPrompt ? `Submitted${scoreSummary}` : cleanAns,
        correct: isCorrect,
        timestamp: new Date().toISOString()
      });
      gymSheet.getRange(i + 1, 8).setValue(JSON.stringify(attempts));

      let kudosAwarded = false;
      if (isCorrect) {
        if (winners.length < 10) {
          winners.push({
            name: displayName,
            house: houseName || "Staff/Guest"
          });
          gymSheet.getRange(i + 1, 7).setValue(JSON.stringify(winners));
        }

        if (admissionNo) {
          kudosAwarded = awardBrainGymHouseKudos_(ss, admissionNo, displayName, houseName, puzzleTitle);
        }
      }

      return {
        correct: isCorrect,
        kudosAwarded: kudosAwarded,
        house: houseName,
        winners: winners,
        message: isCorrect
          ? (kudosAwarded
              ? `🎉 Spot on, ${displayName}${scoreSummary}! You earned +5 House Kudos points for ${houseName || "your"} House!`
              : `🎉 Great job, ${displayName}${scoreSummary}! You solved this edition's Brain Gym!`)
          : `Nice try${scoreSummary}! Check back on Monday when the official answer key unlocks.`
      };
    }
  }
  throw new Error("Puzzle not found.");
}

function awardBrainGymHouseKudos_(ss, admissionNo, studentName, houseName, puzzleTitle) {
  try {
    const kudosSheet = ss.getSheetByName("Kudos_Log") || ss.getSheetByName("Rhino_ShoutOuts") || ss.getSheetByName("Kudos");
    if (!kudosSheet) return false;

    const id = "KUD-GYM-" + new Date().getTime();
    kudosSheet.appendRow([
      id,
      new Date(),
      admissionNo,
      studentName,
      houseName || "Python",
      "Brain Gym Champion",
      5,
      "Solved The Rhino Roar Brain Gym: " + puzzleTitle,
      "The Rhino Roar Bot"
    ]);
    return true;
  } catch (err) {
    Logger.log("Kudos auto-award skipped: " + err.message);
    return false;
  }
}

/**
 * 6. ENGAGEMENT ACTIONS
 */
function incrementMagazineReadCount(editionId) {
  const sheet = getBackendSheet_().getSheetByName("Magazine_Editions");
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === editionId) {
      const nextCount = Number(data[i][10] || 0) + 1;
      sheet.getRange(i + 1, 11).setValue(nextCount);
      return nextCount;
    }
  }
}

function recordMagazineReaction(editionId, emoji) {
  const sheet = getBackendSheet_().getSheetByName("Magazine_Editions");
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === editionId) {
      const reactions = JSON.parse(data[i][11] || '{"👏":0,"😂":0,"🔥":0}');
      reactions[emoji] = (reactions[emoji] || 0) + 1;
      sheet.getRange(i + 1, 12).setValue(JSON.stringify(reactions));
      return reactions;
    }
  }
}

function submitPollVote(pollId, optionSelected) {
  const email = Session.getActiveUser().getEmail().trim().toLowerCase();
  const ss = getBackendSheet_();
  let voteSheet = ss.getSheetByName("Magazine_Poll_Votes");
  if (!voteSheet) {
    setupRhinoRoarBackend();
    voteSheet = ss.getSheetByName("Magazine_Poll_Votes");
  }

  const existingVotes = voteSheet.getDataRange().getValues().slice(1);
  if (existingVotes.some(r => r[1] === pollId && String(r[2]).trim().toLowerCase() === email)) {
    throw new Error("You have already voted in this edition's poll!");
  }

  const sheet = ss.getSheetByName("Magazine_Polls");
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === pollId) {
      const votes = JSON.parse(data[i][4] || "{}");
      votes[optionSelected] = (votes[optionSelected] || 0) + 1;
      sheet.getRange(i + 1, 5).setValue(JSON.stringify(votes));
      voteSheet.appendRow(["VOTE-" + new Date().getTime(), pollId, email, optionSelected, new Date()]);
      return votes;
    }
  }
}

function submitStudentIdea(category, content) {
  const email = Session.getActiveUser().getEmail();
  const sheet = getBackendSheet_().getSheetByName("Magazine_Submissions");
  const id = "SUB-" + new Date().getTime();
  sheet.appendRow([id, new Date(), email, email.split("@")[0], "Reader", category, content, "Pending"]);
  return { success: true, message: "Sent to The Rhino Roar editorial team!" };
}

/**
 * 7. STUDENT & STAFF EDITOR STUDIO CONTROLS
 */
function publishNewMagazinePoll(question, optionsArray) {
  const email = Session.getActiveUser().getEmail();
  if (!isRhinoEditor_(email)) throw new Error("Only Rhino Roar editors can publish polls.");

  const ss = getBackendSheet_();
  const edSheet = ss.getSheetByName("Magazine_Editions");
  const edRows = edSheet.getDataRange().getValues();
  const latestEdId = edRows.length > 1 ? edRows[edRows.length - 1][0] : "LATEST";

  const sheet = ss.getSheetByName("Magazine_Polls");
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][5] === "OPEN") sheet.getRange(i + 1, 6).setValue("CLOSED");
  }

  const votesObj = {};
  optionsArray.forEach(opt => { votesObj[opt] = 0; });
  sheet.appendRow([
    "POLL-" + new Date().getTime(),
    latestEdId,
    question,
    JSON.stringify(optionsArray),
    JSON.stringify(votesObj),
    "OPEN"
  ]);
  return { success: true };
}

function publishNewBrainGym(title, promptText, answerKey, unlockDateStr) {
  const email = Session.getActiveUser().getEmail();
  if (!isRhinoEditor_(email)) throw new Error("Only Rhino Roar editors can publish Brain Gym puzzles.");

  const ss = getBackendSheet_();
  const edSheet = ss.getSheetByName("Magazine_Editions");
  const edRows = edSheet.getDataRange().getValues();
  const latestEdId = edRows.length > 1 ? edRows[edRows.length - 1][0] : "LATEST";

  const sheet = ss.getSheetByName("Magazine_BrainGym");
  const unlockDate = unlockDateStr ? new Date(unlockDateStr + "T08:00:00") : new Date();

  sheet.appendRow([
    "GYM-" + new Date().getTime(),
    latestEdId,
    title,
    promptText,
    answerKey,
    unlockDate,
    JSON.stringify([]),
    JSON.stringify([])
  ]);
  return { success: true };
}

function updateSubmissionStatus(rowNumber, newStatus) {
  const email = Session.getActiveUser().getEmail();
  if (!isRhinoEditor_(email)) throw new Error("Unauthorized.");
  const sheet = getBackendSheet_().getSheetByName("Magazine_Submissions");
  sheet.getRange(rowNumber, 8).setValue(newStatus);
  return { success: true };
}