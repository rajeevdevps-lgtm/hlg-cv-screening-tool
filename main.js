
/**
 * HLG Business Solutions - Automated CV Screening Tool
 *
 * Security:
 * - Store GEMINI_API_KEY in Project Settings -> Script Properties.
 * - Optional: set GEMINI_MODEL in Script Properties (defaults to gemini-3.5-flash-lite).
 *
 * Triggers (installable - do NOT rely on simple onEdit):
 * 1. handleFormSubmit -> From spreadsheet -> On form submit
 * 2. handleDecisionEdit -> From spreadsheet -> On edit
 */

const CONFIG = {
  RESPONSES_SHEET: 'Form Responses 1',
  JD_SHEET: 'Job Descriptions',
  DEFAULT_MODEL: 'gemini-3.5-flash-lite',

  // 1-based column indices in "Form Responses 1"
  COL: {
    TIMESTAMP: 1,       // A (Form)
    NAME: 2,            // B (Form)
    EMAIL: 3,           // C (Form)
    POSITION: 4,        // D (Form)
    CV_URL: 5,          // E (Form)
    PHONE: 6,           // F
    EXPERIENCE: 7,      // G
    SKILLS: 8,          // H
    SCORE: 9,           // I (numeric only so sorting works cleanly)
    CATEGORY: 10,       // J
    STRENGTHS: 11,      // K
    MISSING: 12,        // L
    REASON: 13,         // M
    DUPLICATE: 14,      // N
    STATUS: 15,         // O
    HR_DECISION: 16,    // P (Dropdown)
    EMAIL_SENT_AT: 17,  // Q (Lock against double-send)
    EMAIL_STATUS: 18    // R
  },

  DECISIONS: ['Pending', 'Shortlist', 'Reject', 'Request Info'],
  CATEGORIES: ['Highly Suitable', 'Suitable', 'Not Suitable'],
  MAX_CV_CHARS: 15000
};

/**
 * Run ONCE manually after linking the Google Form to initialize
 * extra columns, HR Decision dropdowns, formatting, and the JD tab.
 */
function setupSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.RESPONSES_SHEET);
  if (!sheet) {
    throw new Error(`Sheet "${CONFIG.RESPONSES_SHEET}" not found. Link your Google Form first.`);
  }

  const extraHeaders = [
    'Phone',
    'Years of Experience',
    'Key Skills',
    'Score (0-100)',
    'Category',
    'Strengths',
    'Missing Requirements',
    'Reason for Score',
    'Duplicate?',
    'Processing Status / Error',
    'HR Decision',
    'Email Sent At',
    'Email Status'
  ];

  sheet.getRange(1, CONFIG.COL.PHONE, 1, extraHeaders.length)
    .setValues([extraHeaders])
    .setFontWeight('bold');

  // HR Decision dropdown validation
  const decisionRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(CONFIG.DECISIONS, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, CONFIG.COL.HR_DECISION, 999, 1).setDataValidation(decisionRule);

  // Clean number & timestamp formatting
  sheet.getRange(2, CONFIG.COL.SCORE, 999, 1).setNumberFormat('0');
  sheet.getRange(2, CONFIG.COL.EMAIL_SENT_AT, 999, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');

  // Create/populate editable Job Descriptions tab
  let jdSheet = ss.getSheetByName(CONFIG.JD_SHEET);
  if (!jdSheet) {
    jdSheet = ss.insertSheet(CONFIG.JD_SHEET);
  }
  if (jdSheet.getLastRow() === 0) {
    jdSheet.getRange(1, 1, 3, 5).setValues([
      ['Position', 'Experience', 'Education', 'Must Have', 'Good to Have'],
      [
        'CRM Executive',
        '2+ years in customer service or CRM',
        "Any bachelor's degree",
        'Good English, CRM software, Excel or Google Sheets',
        'Arabic, Zoho CRM'
      ],
      [
        'Junior Accountant',
        '1+ year in accounting',
        'B.Com or equivalent',
        'Tally or Zoho Books, Excel, bank reconciliation',
        'VAT knowledge, Arabic'
      ]
    ]);
    jdSheet.getRange(1, 1, 1, 5).setFontWeight('bold');
    jdSheet.autoResizeColumns(1, 5);
  }

  Logger.log('Setup complete. Now add GEMINI_API_KEY in Script Properties and create triggers.');
}

/**
 * Installable trigger: From spreadsheet -> On form submit
 * Reads the CV, checks duplicates, scores with AI, sets HR Decision = Pending, and sorts.
 * NEVER sends emails.
 */
function handleFormSubmit(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    throw new Error('Could not acquire script lock for form submission.');
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(CONFIG.RESPONSES_SHEET);
    if (!sheet) throw new Error(`Missing sheet: ${CONFIG.RESPONSES_SHEET}`);

    const row = e && e.range ? e.range.getRow() : sheet.getLastRow();
    const rowData = sheet.getRange(row, 1, 1, CONFIG.COL.EMAIL_STATUS).getValues()[0];

    const timestamp = rowData[CONFIG.COL.TIMESTAMP - 1];
    const name = String(rowData[CONFIG.COL.NAME - 1] || '').trim();
    const email = String(rowData[CONFIG.COL.EMAIL - 1] || '').trim();
    const position = String(rowData[CONFIG.COL.POSITION - 1] || '').trim();
    const cvUrl = String(rowData[CONFIG.COL.CV_URL - 1] || '').trim();

    // Every new submission starts as Pending
    sheet.getRange(row, CONFIG.COL.HR_DECISION).setValue('Pending');

    // Duplicate check: same email + same position (case-insensitive)
    const duplicateMsg = checkDuplicate(sheet, row, email, position);
    sheet.getRange(row, CONFIG.COL.DUPLICATE).setValue(duplicateMsg);

    // Load matching Job Description from the editable JD tab
    const jd = getJobDescription(ss, position);
    if (!jd) {
      writeError(sheet, row, `Error: No job description found for position "${position}".`);
      sortApplications(sheet);
      return;
    }

    // Extract CV text safely (one bad file must never stop future submissions)
    let cvText = '';
    try {
      cvText = extractCvText(cvUrl);
    } catch (err) {
      writeError(sheet, row, `CV Read Error: ${err.message}`);
      sortApplications(sheet);
      return;
    }

    // Call Gemini API safely
    let aiResult;
    try {
      aiResult = scoreCvWithGemini(cvText, jd, position, name);
    } catch (err) {
      writeError(sheet, row, `AI Screening Error: ${err.message}`);
      sortApplications(sheet);
      return;
    }

    // Write structured screening results back to the row
    sheet.getRange(row, CONFIG.COL.PHONE, 1, 8).setValues([[
      aiResult.phone,
      aiResult.years_of_experience,
      aiResult.key_skills,
      aiResult.score,
      aiResult.category,
      aiResult.strengths,
      aiResult.missing_requirements,
      aiResult.reason
    ]]);

    const status = duplicateMsg.startsWith('YES')
      ? 'Screened (Duplicate flagged)'
      : 'Screened';
    sheet.getRange(row, CONFIG.COL.STATUS).setValue(status);

    // Ensure timestamp exists in column A even during manual tests
    if (!timestamp) {
      sheet.getRange(row, CONFIG.COL.TIMESTAMP).setValue(new Date());
    }

    // Sort by Position A-Z, then Score highest-to-lowest
    sortApplications(sheet);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Installable trigger: From spreadsheet -> On edit
 * Sends an email ONLY when HR selects Shortlist, Reject, or Request Info,
 * and NEVER sends twice for the same row.
 */
function handleDecisionEdit(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  if (sheet.getName() !== CONFIG.RESPONSES_SHEET) return;
  if (e.range.getNumRows() !== 1 || e.range.getNumColumns() !== 1) return;

  const row = e.range.getRow();
  const col = e.range.getColumn();
  if (row < 2 || col !== CONFIG.COL.HR_DECISION) return;

  const decision = String(e.value || '').trim();
  if (!['Shortlist', 'Reject', 'Request Info'].includes(decision)) return;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return;

  try {
    const emailSentAtCell = sheet.getRange(row, CONFIG.COL.EMAIL_SENT_AT);
    const emailStatusCell = sheet.getRange(row, CONFIG.COL.EMAIL_STATUS);

    // Guardrail: never send the same email (or any second decision email) twice
    if (emailSentAtCell.getValue()) {
      SpreadsheetApp.getActiveSpreadsheet().toast(
        `Email was already sent for row ${row} at ${emailSentAtCell.getDisplayValue()}. No duplicate sent.`,
        'Email Blocked',
        6
      );
      return;
    }

    const rowData = sheet.getRange(row, 1, 1, CONFIG.COL.POSITION).getValues()[0];
    const name = String(rowData[CONFIG.COL.NAME - 1] || 'Candidate').trim();
    const email = String(rowData[CONFIG.COL.EMAIL - 1] || '').trim();
    const position = String(rowData[CONFIG.COL.POSITION - 1] || '').trim();

    if (!email || !email.includes('@')) {
      emailStatusCell.setValue(`Error: Invalid email "${email}"`);
      return;
    }

    const { subject, body } = buildEmailTemplate(decision, name, position);
    MailApp.sendEmail({
      to: email,
      subject: subject,
      body: body
    });

    const now = new Date();
    emailSentAtCell.setValue(now);
    emailStatusCell.setValue(`Sent (${decision})`);
  } catch (err) {
    sheet.getRange(row, CONFIG.COL.EMAIL_STATUS).setValue(`Email Error: ${err.message}`);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Checks if an earlier submission already used the same email AND position.
 * Uses the original submission Timestamp (not row number) because rows are sorted.
 */
function checkDuplicate(sheet, currentRow, email, position) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2 || !email || !position) return 'No';

  const normalizedEmail = email.toLowerCase().trim();
  const normalizedPos = position.toLowerCase().trim();
  const data = sheet.getRange(2, 1, lastRow - 1, CONFIG.COL.POSITION).getValues();

  for (let i = 0; i < data.length; i++) {
    const rowNum = i + 2;
    if (rowNum === currentRow) continue;

    const otherEmail = String(data[i][CONFIG.COL.EMAIL - 1] || '').toLowerCase().trim();
    const otherPos = String(data[i][CONFIG.COL.POSITION - 1] || '').toLowerCase().trim();

    if (otherEmail === normalizedEmail && otherPos === normalizedPos) {
      const ts = data[i][CONFIG.COL.TIMESTAMP - 1];
      const formattedTs = ts instanceof Date
        ? Utilities.formatDate(ts, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')
        : String(ts || 'earlier');
      return `YES - Duplicate (first applied ${formattedTs})`;
    }
  }
  return 'No';
}

/**
 * Reads the matching job description row from the "Job Descriptions" sheet.
 */
function getJobDescription(ss, position) {
  const jdSheet = ss.getSheetByName(CONFIG.JD_SHEET);
  if (!jdSheet || jdSheet.getLastRow() < 2) return null;

  const target = position.toLowerCase().trim();
  const rows = jdSheet.getRange(2, 1, jdSheet.getLastRow() - 1, 5).getValues();

  for (const r of rows) {
    if (String(r[0] || '').toLowerCase().trim() === target) {
      return {
        position: String(r[0]).trim(),
        experience: String(r[1] || '').trim(),
        education: String(r[2] || '').trim(),
        mustHave: String(r[3] || '').trim(),
        goodToHave: String(r[4] || '').trim()
      };
    }
  }
  return null;
}

/**
 * Extracts text from a Google Drive PDF or DOCX using Drive API v3 conversion
 * into a temporary Google Doc, then ALWAYS deletes the temp file.
 */
function extractCvText(cvUrl) {
  const fileId = extractDriveFileId(cvUrl);
  if (!fileId) {
    throw new Error('Could not find a valid Google Drive file ID in the CV link.');
  }

  const file = DriveApp.getFileById(fileId);
  const size = file.getSize();
  if (size === 0) {
    throw new Error('Uploaded file is blank (0 bytes).');
  }

  const mimeType = file.getMimeType();
  const supportedConvertTypes = [
    MimeType.PDF,
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    'application/msword'
  ];

  // Handle plain text directly if ever uploaded
  if (mimeType === MimeType.PLAIN_TEXT) {
    const txt = file.getBlob().getDataAsString().trim();
    if (txt.length < 20) throw new Error('CV text is too short or blank.');
    return txt.slice(0, CONFIG.MAX_CV_CHARS);
  }

  // Handle native Google Doc directly
  if (mimeType === MimeType.GOOGLE_DOCS) {
    const txt = DocumentApp.openById(fileId).getBody().getText().trim();
    if (txt.length < 20) throw new Error('Google Doc CV is blank or too short.');
    return txt.slice(0, CONFIG.MAX_CV_CHARS);
  }

  if (!supportedConvertTypes.includes(mimeType)) {
    throw new Error(`Unsupported file type (${mimeType}). Upload PDF or DOCX.`);
  }

  let tempDocId = null;
  try {
    const tempFile = Drive.Files.copy(
      { name: `TEMP_CV_${fileId}`, mimeType: MimeType.GOOGLE_DOCS },
      fileId,
      { supportsAllDrives: true }
    );
    tempDocId = tempFile.id;

    const text = DocumentApp.openById(tempDocId).getBody().getText().trim();
    if (text.length < 20) {
      throw new Error('No readable text found (file may be blank, corrupted, or an unreadable scan).');
    }
    return text.slice(0, CONFIG.MAX_CV_CHARS);
  } catch (err) {
    throw new Error(`Failed to parse ${file.getName()}: ${err.message}`);
  } finally {
    if (tempDocId) {
      try {
        DriveApp.getFileById(tempDocId).setTrashed(true);
      } catch (cleanupErr) {
        Logger.log(`Temp cleanup warning for ${tempDocId}: ${cleanupErr.message}`);
      }
    }
  }
}

/**
 * Extracts a Drive file ID from common Google Form file-upload URL formats.
 */
function extractDriveFileId(url) {
  if (!url) return null;
  const text = String(url).trim();
  const idParam = text.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (idParam) return idParam[1];
  const pathMatch = text.match(/\/d\/([a-zA-Z0-9_-]+)/);
  if (pathMatch) return pathMatch[1];
  return null;
}

/**
 * Calls the Gemini API (free tier) using GEMINI_API_KEY from Script Properties.
 */
function scoreCvWithGemini(cvText, jd, position, candidateName) {
  const props = PropertiesService.getScriptProperties();
  const apiKey = props.getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    throw new Error('GEMINI_API_KEY is missing from Script Properties.');
  }
  const model = props.getProperty('GEMINI_MODEL') || CONFIG.DEFAULT_MODEL;
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent`;

  const prompt = `You are an HR screening assistant for HLG Business Solutions (Riyadh).
Evaluate the candidate CV ONLY against the job description below. Do not invent facts not present in the CV.

JOB POSITION: ${position}
JOB DESCRIPTION:
- Experience: ${jd.experience}
- Education: ${jd.education}
- Must have: ${jd.mustHave}
- Good to have: ${jd.goodToHave}

CANDIDATE NAME (from form): ${candidateName}
CV TEXT:
"""
${cvText}
"""

Scoring rubric:
- 75 to 100 -> "Highly Suitable" (meets experience, education, and all/nearly all must-haves)
- 50 to 74 -> "Suitable" (partial match, missing 1-2 requirements or slightly under experience)
- 0 to 49 -> "Not Suitable" (major gaps in must-haves, unrelated field, or insufficient experience)

Return ONLY valid JSON with these exact keys:
{
  "phone": "phone number from CV or 'Not found'",
  "years_of_experience": "concise estimate e.g. '3 years' or 'Not found'",
  "key_skills": "comma-separated relevant skills from CV",
  "score": 0,
  "category": "Highly Suitable | Suitable | Not Suitable",
  "strengths": "concise strengths matching the JD",
  "missing_requirements": "missing must-have/good-to-have items or 'None'",
  "reason": "2-3 clear sentences tying the score directly to evidence in the CV"
}`;

  const payload = {
    contents: [{ parts: [{ text: prompt }] }],
    generationConfig: {
      temperature: 0.1,
      responseMimeType: 'application/json'
    }
  };

  const response = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-goog-api-key': apiKey },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const code = response.getResponseCode();
  const rawBody = response.getContentText();
  if (code < 200 || code >= 300) {
    throw new Error(`HTTP ${code}: ${rawBody.slice(0, 200)}`);
  }

  const parsedEnvelope = JSON.parse(rawBody);
  const textOut = parsedEnvelope?.candidates?.[0]?.content?.parts?.[0]?.text;
  if (!textOut) {
    throw new Error('AI returned an empty response.');
  }

  const cleaned = textOut.replace(/```json\s*|```/g, '').trim();
  const data = JSON.parse(cleaned);

  const numericScore = Number(data.score);
  const safeScore = Number.isFinite(numericScore)
    ? Math.max(0, Math.min(100, Math.round(numericScore)))
    : '';

  const category = CONFIG.CATEGORIES.includes(data.category)
    ? data.category
    : (safeScore !== '' ? (safeScore >= 75 ? 'Highly Suitable' : safeScore >= 50 ? 'Suitable' : 'Not Suitable') : '');

  return {
    phone: String(data.phone || 'Not found').trim(),
    years_of_experience: String(data.years_of_experience || 'Not found').trim(),
    key_skills: String(data.key_skills || 'Not found').trim(),
    score: safeScore,
    category: category,
    strengths: String(data.strengths || 'None noted').trim(),
    missing_requirements: String(data.missing_requirements || 'None').trim(),
    reason: String(data.reason || '').trim()
  };
}

/**
 * Writes a clear error message without breaking the sheet sort order
 * (keeps Score blank so text errors don't float above numeric scores).
 */
function writeError(sheet, row, message) {
  sheet.getRange(row, CONFIG.COL.SCORE).clearContent();
  sheet.getRange(row, CONFIG.COL.STATUS).setValue(message);
}

/**
 * Sorts all application rows by Position (A-Z), then Score (highest first).
 */
function sortApplications(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return;

  const dataRange = sheet.getRange(2, 1, lastRow - 1, CONFIG.COL.EMAIL_STATUS);
  dataRange.sort([
    { column: CONFIG.COL.POSITION, ascending: true },
    { column: CONFIG.COL.SCORE, ascending: false }
  ]);
}

/**
 * Email templates for HR-approved decisions only.
 */
function buildEmailTemplate(decision, name, position) {
  if (decision === 'Shortlist') {
    return {
      subject: `Interview Invitation – ${position} | HLG Business Solutions`,
      body:
        `Dear ${name},\n\n` +
        `Thank you for applying for the ${position} position at HLG Business Solutions. ` +
        `We are pleased to let you know that you have been shortlisted for the next stage.\n\n` +
        `Our HR team will follow up shortly with interview timings.\n\n` +
        `Best regards,\nHR Team\nHLG Business Solutions`
    };
  }
  if (decision === 'Reject') {
    return {
      subject: `Application Update – ${position} | HLG Business Solutions`,
      body:
        `Dear ${name},\n\n` +
        `Thank you for taking the time to apply for the ${position} position at HLG Business Solutions. ` +
        `After carefully reviewing your profile, we have decided not to move forward with your application at this time.\n\n` +
        `We appreciate your interest and wish you all the best in your job search.\n\n` +
        `Best regards,\nHR Team\nHLG Business Solutions`
    };
  }
  return {
    subject: `Additional Information Requested – ${position} | HLG Business Solutions`,
    body:
      `Dear ${name},\n\n` +
      `Thank you for applying for the ${position} position at HLG Business Solutions. ` +
      `Before we proceed to the next step, could you please reply with:\n` +
      `1. Your current notice period\n` +
      `2. Expected monthly salary\n` +
      `3. Confirmation of your availability in Riyadh\n\n` +
      `Best regards,\nHR Team\nHLG Business Solutions`
  };
}
