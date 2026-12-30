

// ============================================================================
// GLOBAL CONSTANTS
// ============================================================================
const JD_FOLDER_ID = '1xW1imy0UQDN01Fw8eldQMzWpjScBLhQd';
const RESUME_FOLDER_ID = '1PPo2EYh6GbOySIHZaSWxhcBTVVUXYOxK';

/**
 * Unified Database Schema (used only by initDB() to create missing sheets)
 */
const DB_SCHEMA = {
  'USERS': ['Email', 'Name', 'Role', 'Status', 'LastLogin', 'CreatedAt'],
  'FMS': ['Timestamp', 'Request_No', 'Requested_By', 'Department', 'Designation', 'Experience_Required', 'OFFERING CTC', 'Profile Type', 'Gender_Preffered', 'Qualification', 'Essential_Skills', 'JD', 'Vacancy', 'Work_Location', 'Urgency_Level', 'Remarks', 'Approval_Status', 'Planned4', 'Actual4', 'JD_ID', 'Request_ID', 'JD_Title', 'Website', 'Naukri', 'LinkedIn', 'Indeed', 'Shine', 'Remarks4', 'Closing_Status'],
  'Candidate_Data': ['Candidate ID', 'Request_No', 'Timestamp', 'Candidate_Name', 'Candidate_email', 'Candidate_Contact', 'Source', 'Referred_By_Name', 'Referred_By_Email', 'Resume_Link', 'Department', 'Designation', 'Current_Location', 'Age', 'Qualification', 'Total_experience', 'Current_status Employed/Unemployed ', 'If Employed Notice_period Time', 'Current CTC', 'Expected_CTC', 'Screening_Status', 'Screening_Remarks', 'Screened_By', 'Calling_Status', 'Calling_Attempt', 'Calling_Score', 'Calling_Remark', 'Caller_Name', 'IQ_Test_Sent', 'IQ_Test_Link', 'IQ_Test_Status', 'IQ_Score', 'IQ_Remarks', 'Assignment_Status', 'Assignment_Score', 'Final_Status', 'Joining_Date'],
  'LEAD_MASTER': ['Lead_ID', 'Job_ID', 'Name', 'Email', 'Phone', 'Source', 'Current_Stage', 'Score', 'Status', 'LastAction', 'Timestamp'],
  'CALL_HISTORY': ['History_ID', 'Candidate_ID', 'Name', 'Outcome', 'Callback_Time', 'Total_Score', 'Remarks', 'Caller', 'Timestamp'],
  'CALLING_QUESTIONS': ['Question_ID', 'Question', 'Weightage'],
  'INTERVIEW_LOGS': ['Log_ID', 'Lead_ID', 'Round', 'Interviewer', 'Feedback', 'Status', 'Timestamp'],
  'TECHNICAL_ANSWERS': ['Timestamp', 'Candidate_ID', 'Candidate_Name', 'Domain', 'Question', 'Answer']
};


// ============================================================================
// ONE-TIME SETUP / AUTHORIZATION (run manually from the editor)
// ============================================================================

/** Run ONCE to trigger the Calendar authorization popup. */
function forceCalendarAuth() {
  try {
    CalendarApp.getDefaultCalendar().getName();
    Calendar.CalendarList.list();
    Logger.log("Calendar authorization successful!");
  } catch (e) {
    Logger.log("Auth Trigger Error: " + e.message);
  }
}

function triggerAuth() {
  MailApp.getRemainingDailyQuota();
  Drive.Files.list();
}

function authorizeScript() {
  const jd_folder = DriveApp.getFolderById(JD_FOLDER_ID);
  const resume_folder = DriveApp.getFolderById(RESUME_FOLDER_ID);
  SpreadsheetApp.getActiveSpreadsheet();
  Logger.log("Authorization Successful! Accessing Folder: " + jd_folder.getName());
  Logger.log("Authorization Successful! Accessing Folder: " + resume_folder.getName());
}

/** Creates missing sheets and headers based on DB_SCHEMA. */
function initDB() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    for (let sheetName in DB_SCHEMA) {
      if (!ss.getSheetByName(sheetName)) {
        const sheet = ss.insertSheet(sheetName);
        sheet.appendRow(DB_SCHEMA[sheetName]);
        sheet.getRange(1, 1, 1, DB_SCHEMA[sheetName].length)
             .setFontWeight('bold')
             .setBackground('#2D5C00')
             .setFontColor('#ffffff');
        sheet.setFrozenRows(1);
      }
    }
  } catch (e) {
    Logger.log("DB Init Error: " + e.message);
  } finally {
    lock.releaseLock();
  }
}

/** Creates Calling_Questions / CALL_HISTORY sheets if missing. */
function initializeCallingSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  if (!ss.getSheetByName('Calling_Questions')) {
    const qSheet = ss.insertSheet('Calling_Questions');
    qSheet.appendRow(['Question_ID', 'Question']);
    qSheet.getRange(1, 1, 1, 2).setBackground('#2D5C00').setFontColor('#ffffff').setFontWeight('bold');
    for (let i = 1; i <= 5; i++) qSheet.appendRow(['Q' + i, 'Standard Evaluation Question ' + i]);
  }

  if (!ss.getSheetByName('CALL_HISTORY')) {
    const hSheet = ss.insertSheet('CALL_HISTORY');
    hSheet.appendRow(['History_ID', 'Candidate_ID', 'Name', 'Outcome', 'Callback_Time', 'Total_Score', 'Remarks', 'Caller', 'Timestamp']);
    hSheet.getRange(1, 1, 1, 9).setBackground('#2D5C00').setFontColor('#ffffff').setFontWeight('bold');
  }
}


// ============================================================================
// 1. ROUTING, LOGIN & SECURITY
// ============================================================================

function doGet(e) {
  // 0. PUBLIC ONBOARDING PAGES (?onb=docs|join&cid=CAN-xxxx&k=KEY)
  if (e.parameter.onb) {
    const t = HtmlService.createTemplateFromFile('Onboardingpublic');
    t.mode = (e.parameter.onb === 'join') ? 'join' : 'docs';
    t.cid = e.parameter.cid || '';
    t.key = e.parameter.k || '';
    return t.evaluate()
      .setTitle(t.mode === 'join' ? 'Joining Form - NavaBharath' : 'Document Upload - NavaBharath')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  // 1. PUBLIC CANDIDATE FORM (?req=REQxxx)
  if (e.parameter.req) {
    try {
      var template = HtmlService.createTemplateFromFile('CandidateForm');
      template.reqNo = e.parameter.req;
      return template.evaluate()
        .setTitle('Job Application - NavaBharath')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    } catch (err) {
      return HtmlService.createHtmlOutput("Error loading form: " + err.toString());
    }
  }

  // 2. Login page removed — HRMS opens only from the Central Portal (SSO)

  // 3. MAIN HRMS DASHBOARD
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Navabharath HRMS')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function processLogin(email, password) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('USERS');
    const data = sheet.getDataRange().getValues();
    const headers = data[0];

    const emailIdx = headers.indexOf('Email');
    const passIdx = headers.indexOf('Password');
    const statusIdx = headers.indexOf('Status');
    const nameIdx = headers.indexOf('Name');
    const roleIdx = headers.indexOf('Role');

    const em = String(email || '').trim().toLowerCase();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][emailIdx]).trim().toLowerCase() === em && String(data[i][passIdx]) === String(password)) {
        if (data[i][statusIdx] !== 'Active') return { success: false, message: "Account Inactive" };

        const userObj = { email: em, name: data[i][nameIdx], role: data[i][roleIdx] };
        const expTime = new Date().getTime() + 8 * 60 * 60 * 1000; // 8 hours
        return { success: true, user: userObj, exp: expTime, sig: hrmsSessionSig_(userObj, expTime) };
      }
    }
    return { success: false, message: "Invalid Email or Password" };
  } catch (e) {
    return { success: false, message: "Server Error: " + e.toString() };
  }
}
/** Session signature (SSO_SECRET in Script properties) — the browser cannot change the user, role or expiry. */
function hrmsSessionSig_(user, exp) {
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty('SSO_SECRET') || props.getProperty('HRMS_SESSION_SECRET');
  if (!secret) {                                   // no secret yet: create one for this project and keep it
    secret = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('HRMS_SESSION_SECRET', secret);
  }
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(
    String(user.email || '').toLowerCase() + '|' + user.name + '|' + user.role + '|' + exp, secret));
}

/** Validates the signed session object sent by the page. */
function checkAuth(clientAuth) {
  try {
    if (clientAuth && clientAuth.user && clientAuth.exp && clientAuth.sig &&
        Date.now() < parseInt(clientAuth.exp, 10) &&
        clientAuth.sig === hrmsSessionSig_(clientAuth.user, clientAuth.exp)) {
      return { success: true, user: clientAuth.user };
    }
  } catch (e) {
    Logger.log("Auth Check Error: " + e.toString());
  }
  return { success: false };
}

/**
 * NAVABHARATH CENTRAL HUB SSO: checks the hub's signed link and starts an 8-hour HRMS session.
 * Name and Role come from the USERS sheet when the email is listed there (needed for "Requested_By"),
 * otherwise from the hub (module role ADMIN = Admin, others = HR).
 */
function verifyHubSso(p) {
  try {
    p = p || {};
    const email = String(p.loginEmail || '').trim().toLowerCase();
    if (!email) throw new Error('No hub user received.');
    const secret = PropertiesService.getScriptProperties().getProperty('SSO_SECRET');
    if (!secret) throw new Error('SSO_SECRET is not set in Script properties.');
    const role = String(p.moduleRole || ''), exp = String(p.ssoExp || '');
    if (!exp || Number(exp) < Date.now()) throw new Error('Hub link expired. Open HRMS again from the Central Hub.');
    const want = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(email + '|' + role + '|' + exp, secret));
    if (want !== String(p.ssoSig || '')) throw new Error('Invalid hub link. Open HRMS again from the Central Hub.');

    let name = String(p.loginName || email).trim();
    let hrmsRole = /^admin$/i.test(role) ? 'Admin' : 'HR';
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('USERS');
    if (sh) {
      const d = sh.getDataRange().getValues(), h = d[0].map(x => String(x).trim());
      const ei = h.indexOf('Email'), ni = h.indexOf('Name'), ri = h.indexOf('Role'), si = h.indexOf('Status');
      for (let i = 1; i < d.length; i++) {
        if (ei > -1 && String(d[i][ei]).trim().toLowerCase() === email) {
          if (si > -1 && String(d[i][si]).trim() && String(d[i][si]).trim() !== 'Active') throw new Error('Your HRMS account is inactive.');
          if (ni > -1 && d[i][ni]) name = String(d[i][ni]).trim();
          if (ri > -1 && d[i][ri]) hrmsRole = String(d[i][ri]).trim();
          break;
        }
      }
    }
    const user = { email: email, name: name, role: hrmsRole };
    const expMs = Date.now() + 8 * 60 * 60 * 1000;
    return { success: true, user: user, exp: expMs, sig: hrmsSessionSig_(user, expMs) };
  } catch (e) {
    Logger.log("Hub SSO Error: " + e.message);
    return { success: false, message: e.message };
  }
}

function clearCache() {
  CacheService.getScriptCache().removeAll(['dashboard_stats']);
}

function performLogout() {
  try {
    PropertiesService.getUserProperties().deleteAllProperties();
    return { success: true };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

/** Helper to include separate HTML/JS files into the main Index */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/** Wrapper to authenticate and execute backend requests safely. */
function apiWrapper(clientAuth, actionFunction) {
  try {
    const auth = checkAuth(clientAuth);
    if (!auth.success) return { success: false, message: "Access Denied: Session Expired or Invalid", code: 401 };

    // Execute exactly what was asked, Frontend API cache handle karega caching safely!
    const result = actionFunction(auth.user);
    const safeResult = JSON.parse(JSON.stringify(result));
    
    return { success: true, data: safeResult };
  } catch (error) {
    Logger.log("API Error: " + error.toString() + "\nStack: " + error.stack);
    return { success: false, message: error.toString(), code: 500 };
  }
}

// ============================================================================
// SSO INTEGRATION: VERIFY TOKEN FROM CENTRAL PORTAL
// ============================================================================
function verifyCentralToken(token, username, role, name) {
  try {
    if (!token) throw new Error("No token provided");

    // Token verify karna
    var parts = token.split('.');
    if (parts.length !== 2) throw new Error("Invalid token format");

    var payloadB64 = parts[0];
    var payloadStr = Utilities.newBlob(Utilities.base64DecodeWebSafe(payloadB64)).getDataAsString();
    var payloadArr = payloadStr.split('|');

    var tUser = payloadArr[0];
    var tExp = parseInt(payloadArr[3], 10);

    if (tUser !== username) throw new Error("User mismatch in token");
    if (Date.now() > tExp) throw new Error("Session Expired");

    // Valid User Object Generate
    var userObj = {
      email: username, 
      name: name || username,
      role: role || 'User'
    };

    var expTime = new Date().getTime() + 8 * 60 * 60 * 1000; // 8 hours local session
    return { success: true, user: userObj, exp: expTime };

  } catch (e) {
    Logger.log("SSO Auth Error: " + e.message);
    return { success: false, message: e.message };
  }
}

/** GET SCRIPT URL (used for redirection) */
function getScriptUrl() {
  return ScriptApp.getService().getUrl();
}


// ============================================================================
// 2. DASHBOARD & ANALYTICS
// ============================================================================

function getDashboardStats(clientAuth, targetName) {
  return apiWrapper(clientAuth, (user) => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // --- 1. IDENTITY OVERRIDE ---
    let effectiveName = targetName || user.name;
    let effectiveRole = user.role;
    if (user.role === 'Admin' && effectiveName && effectiveName !== 'All') {
      effectiveRole = 'HR';
    }

    const allowedReqs = getAllowedRequestNos(effectiveName, effectiveRole);

    let counts = {
      jobs: allowedReqs.length,
      pre_screening: 0,
      calling: 0,
      final_interview: 0,   // Technical
      ceo_interview: 0,     // Management (optional)
      hr_interview: 0,
      decision: 0
    };

    let sources = {};
    let totalHired = 0;
    let totalLeadsCount = 0;

    // --- 2. Master Pool (Master Job Application sheet) ---
    const masterSheet = ss.getSheetByName('Master Job Application');
    if (masterSheet && masterSheet.getLastRow() > 1) {
      const mData = masterSheet.getDataRange().getValues();
      const mHeaders = mData[0].map(h => h.toString().toLowerCase().trim());
      const statIdx = mHeaders.indexOf('status');
      const sIdx = mHeaders.indexOf('source');
      const linkJobIdx = mHeaders.indexOf('link job id');

      for (let i = 1; i < mData.length; i++) {
        const row = mData[i];
        const linkJob = linkJobIdx > -1 ? String(row[linkJobIdx] || "").trim() : "";

        if (effectiveRole === 'Admin' || linkJob === "" || allowedReqs.includes(linkJob)) {
          const status = statIdx > -1 ? String(row[statIdx]).trim() : "";
          if (status !== "Shortlisted" && status !== "Rejected" && status !== "Pipeline") {
            totalLeadsCount++;
            counts.pre_screening++;
            const src = sIdx > -1 ? (String(row[sIdx]).trim() || "Other") : "Other";
            sources[src] = (sources[src] || 0) + 1;
          }
        }
      }
    }

    // --- 3. Tracking Sheet (Candidate_Data: headers Row 7, data Row 8+) ---
    const candSheet = ss.getSheetByName('Candidate_Data');
    if (candSheet && candSheet.getLastRow() >= 7) {
      const cFullRange = candSheet.getRange(7, 1, candSheet.getLastRow() - 6, candSheet.getLastColumn()).getValues();
      const cHeaders = cFullRange[0].map(h => h.toString().toLowerCase().trim().replace(/[^a-z0-9]/g, "_"));

      const reqIdx = cHeaders.indexOf('request_no');
      const idx = {
        screen:     cHeaders.indexOf('screening_status'),
        cStat:      cHeaders.indexOf('calling_status'),
        finIntStat: cHeaders.indexOf('final_interview_status'),
        ceoStat:    cHeaders.indexOf('ceo_decision_status'),
        hrStat:     cHeaders.indexOf('hr_decision_status'),
        finStat:    cHeaders.indexOf('final_status')
      };

      for (let i = 1; i < cFullRange.length; i++) {
        const row = cFullRange[i];
        const rowReqNo = reqIdx > -1 ? String(row[reqIdx] || "").trim() : "";

        if (effectiveRole === 'Admin' || allowedReqs.includes(rowReqNo)) {
          const getVal = (colIdx) => colIdx > -1 ? String(row[colIdx] || "").trim() : "";

          const screen = getVal(idx.screen);
          const call   = getVal(idx.cStat);
          const finInt = getVal(idx.finIntStat);
          const ceo    = getVal(idx.ceoStat);
          const hr     = getVal(idx.hrStat);
          const finDec = getVal(idx.finStat);

          if (screen === 'Shortlisted') {
            totalLeadsCount++;

            // FLOW: Calling -> Technical -> Management (optional) -> HR -> Final Decision
            if (call !== 'Approved' && call !== 'Rejected') {
              counts.calling++;
            } else if (call === 'Approved' && finInt !== 'Selected' && finInt !== 'Rejected') {
              counts.final_interview++;
            } else if (finInt === 'Selected' && !['Selected', 'Rejected', 'Skipped'].includes(ceo)) {
              counts.ceo_interview++;
            } else if ((ceo === 'Selected' || ceo === 'Skipped') && hr !== 'Selected' && hr !== 'Rejected') {
              counts.hr_interview++;
            } else if (hr === 'Selected' && !['Hired', 'Joined', 'Rejected', 'Offer Accepted', 'Declined', 'Revoked / Cancelled'].includes(finDec)) {
              counts.decision++;
            }

            if (['Hired', 'Joined', 'Offer Accepted'].includes(finDec)) {
              totalHired++;
            }
          }
        }
      }
    }

    // --- 4. Final Calculations ---
    const activeInPipeline = counts.calling + counts.final_interview + counts.ceo_interview + counts.hr_interview + counts.decision;
    const conversion = totalLeadsCount > 0 ? ((totalHired / totalLeadsCount) * 100).toFixed(1) : "0.0";

    return {
      activeJobs: counts.jobs,
      totalLeads: totalLeadsCount,
      activeLeads: counts.pre_screening + activeInPipeline,
      conversionRate: conversion,
      funnel: {
        'Requisitions': counts.jobs,
        'Pool': counts.pre_screening,
        'Calling': counts.calling,
        'Interviews': (counts.final_interview + counts.ceo_interview + counts.hr_interview),
        'Hired': totalHired
      },
      sources: sources,
      counts: counts
    };
  });
}

function getDashboardUserList(clientAuth) {
  return apiWrapper(clientAuth, () => getUsersList());
}

/** Returns the URL of the active spreadsheet */
function getSpreadsheetUrl(clientAuth) {
  return apiWrapper(clientAuth, () => SpreadsheetApp.getActiveSpreadsheet().getUrl());
}

function getDailyThought(clientAuth) {
  return apiWrapper(clientAuth, () => getThoughtOfDay_());
}

/** Public (no login) — used on the Login page */
function getPublicDailyThought() {
  try {
    return getThoughtOfDay_();
  } catch (e) {
    return { thought: "Believe in yourself and all that you are.", author: "" };
  }
}

function getThoughtOfDay_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('THOUGHTS');
  if (!sheet) return { thought: "Every day is a new opportunity to grow!", author: "" };

  const rows = sheet.getDataRange().getValues().slice(1).filter(r => r[0] && String(r[0]).trim() !== "");
  if (rows.length === 0) return { thought: "Keep going, success is near!", author: "" };

  const dayOfYear = Math.floor((new Date() - new Date(new Date().getFullYear(), 0, 0)) / 86400000);
  const pick = rows[dayOfYear % rows.length];
  return {
    thought: String(pick[0]).trim(),
    author: pick[1] ? String(pick[1]).trim() : ""
  };
}


// ============================================================================
// 3. JOB REQUISITION & JD POSTING
// ============================================================================

function getJobs(clientAuth, targetName) {
  return apiWrapper(clientAuth, (user) => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('FMS');
    if (!sheet) return [];

    const fullData = sheet.getDataRange().getValues();

    // --- IDENTITY OVERRIDE ---
    let effectiveName = targetName || user.name;
    let effectiveRole = user.role;
    if (user.role === 'Admin' && targetName && targetName !== 'All') {
      effectiveName = targetName;
      effectiveRole = 'HR';
    }

    let headerRowIndex = -1;
    for (let r = 0; r < Math.min(fullData.length, 10); r++) {
      if (fullData[r].join("").toLowerCase().includes("request_no")) {
        headerRowIndex = r; break;
      }
    }
    if (headerRowIndex === -1) return [];

    const headers = fullData[headerRowIndex].map(h => h.toString().toLowerCase().trim());
    const dataRows = fullData.slice(headerRowIndex + 1);
    const respIdx = headers.indexOf('requested_by');

    return dataRows
      .filter(row => {
        if (effectiveRole === 'Admin') return true;
        const namesArray = String(row[respIdx] || "").trim().split(',').map(name => name.trim());
        return namesArray.includes(effectiveName);
      })
      .map((row) => {
        let pDate = row[headers.indexOf('planned4')];
        let formattedPDate = (pDate instanceof Date) ? pDate.toISOString().split('T')[0] : "";
        const reqNo = row[headers.indexOf('request_no')];

        return {
          SNo: String(reqNo),
          Title: row[headers.indexOf('designation')],
          RequestedBy: row[headers.indexOf('requested_by')] || "",
          Responsible: row[headers.indexOf('requested_by')] || "-",
          Department: row[headers.indexOf('department')] || "-",
          Experience: row[headers.indexOf('experience_required')] || "-",
          CTC: row[headers.indexOf('offering ctc (in lpa)')] || "-",
          ProfileType: row[headers.indexOf('profile type')] || "-",
          Specification: row[headers.indexOf('essential_skills')] || "",
          Vacancies: row[headers.indexOf('vacancy')] || 0,
          Status: row[headers.indexOf('approval_status')] || "Pending",
          SubDepartment: row[headers.indexOf('sub_department')] || "",
          NewOrReplacement: row[headers.indexOf('new_or_replacement')] || "New Vacancy",
          ReplacementOf: row[headers.indexOf('replacement_of')] || "",
          ReplacementDesignation: row[headers.indexOf('replacement_designation')] || "",
          VacancyApproved: row[headers.indexOf('vacancy_approved')] || "Pending",

          Qualification: row[headers.indexOf('qualification')] || "",
          Location: row[headers.indexOf('work_location')] || "",
          PlannedDate: formattedPDate,
          Remarks: row[headers.indexOf('remarks')] || "",
          Urgency: row[headers.indexOf('urgency_level')] || "Medium",
          JDLink: row[headers.indexOf('jd')] || "",

          PostingRemarks: row[headers.indexOf('remarks4')] || "",
          Filled: filledCount_(reqNo),
          Applications: applicantCount_(reqNo),
          FormLink: (function () {
            const saved = headers.indexOf('form_link') > -1 ? String(row[headers.indexOf('form_link')] || '').trim() : '';
            return saved || getCandidateFormLink_(reqNo);
          })(),
          Portals: {
            Website: (String(row[headers.indexOf('website')]).toUpperCase() === 'YES'),
            Naukri: (String(row[headers.indexOf('naukri')]).toUpperCase() === 'YES'),
            LinkedIn: (String(row[headers.indexOf('linkedin')]).toUpperCase() === 'YES'),
            Indeed: (String(row[headers.indexOf('indeed')]).toUpperCase() === 'YES'),
            Shine: (String(row[headers.indexOf('shine')]).toUpperCase() === 'YES')
          }
        };
      }).filter(j => j.Title).reverse();
  });
}

/** CREATE JOB — ID format REQnnn */
function createJob(clientAuth, payload) {
  return apiWrapper(clientAuth, (user) => {
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sheet = ss.getSheetByName('FMS');
      if (!sheet) throw new Error("Sheet 'FMS' not found");

      const fullData = sheet.getDataRange().getValues();

      let headerRowIndex = -1;
      for (let r = 0; r < Math.min(fullData.length, 10); r++) {
        if (fullData[r].join("").toLowerCase().includes("request_no")) {
          headerRowIndex = r;
          break;
        }
      }
      if (headerRowIndex === -1) throw new Error("Header row not found in FMS");

      const headers = fullData[headerRowIndex].map(h => h.toString().trim());
      const headerMap = {};
      headers.forEach((h, i) => { headerMap[h] = i; });

      // Generate ID
      const newId = "REQ" + String(sheet.getLastRow() + 1).padStart(3, '0');

      // JD Upload (PDF / Word / Image)
      let jdUrl = '';
      if (payload.jdFile && payload.jdFile.data) {
        const folder = DriveApp.getFolderById(JD_FOLDER_ID);
        const blob = Utilities.newBlob(Utilities.base64Decode(payload.jdFile.data), payload.jdFile.mimeType, jdFileName_(newId, payload.jdFile));
        const file = folder.createFile(blob);
        try {
          file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        } catch (err) {
          console.log(err);
        }
        jdUrl = file.getUrl();
      }

      const newRow = new Array(headers.length).fill("");
      const setVal = (headerName, value) => {
        if (headerMap[headerName] !== undefined) newRow[headerMap[headerName]] = value;
      };

      setVal('Timestamp', new Date());
      setVal('Request_No', newId);
      setVal('Requested_By', user.name);   // login user (auto)
      setVal('Department', payload.department);
      setVal('Sub_Department', payload.subDepartment || '');
      setVal('Designation', payload.title);
      setVal('Experience_Required', payload.experience);
      setVal('OFFERING CTC (in LPA)', payload.ctc);
      setVal('Profile Type', payload.profileType);
      setVal('Gender_Preffered', payload.gender || "Any");
      setVal('Qualification', payload.qualification);
      setVal('Essential_Skills', payload.specification);
      setVal('JD', jdUrl);
      setVal('Vacancy', payload.vacancies);
      setVal('New_or_Replacement', payload.newOrReplacement || 'New Vacancy');
      setVal('Replacement_Of', payload.newOrReplacement === 'Replacement' ? (payload.replacementOf || '') : '');
      setVal('Replacement_Designation', payload.newOrReplacement === 'Replacement' ? (payload.replacementDesignation || '') : '');
      setVal('Vacancy_Approved', payload.vacancyApproved || 'Pending');
      setVal('Work_Location', payload.location);
      setVal('Urgency_Level', payload.urgency);
      setVal('Remarks', payload.remarks);
      setVal('Approval_Status', "Approved");   // Approval gates removed — open immediately
      setVal('JD_ID', "JD-" + newId);
      setVal('Request_ID', newId);
      setVal('JD_Title', payload.title + " JD");
      setVal('Closing_Status', "Open");
      setVal('Form_Link', getCandidateFormLink_(newId));   // form link ready immediately

      ['Website', 'Naukri', 'LinkedIn', 'Indeed', 'Shine'].forEach(p => setVal(p, "No"));

      sheet.appendRow(newRow);
      bumpFmsCache_();   // new job -> ownership cache reset
      return { success: true, message: "Created " + newId + " successfully." };
    } catch (e) {
      Logger.log("Error in createJob: " + e.message);
      throw e;
    } finally {
      lock.releaseLock();
    }
  });
}

function updateJobDetails(clientAuth, payload) {
  return apiWrapper(clientAuth, (user) => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('FMS');
    const fullData = sheet.getDataRange().getValues();

    let headerRowIndex = -1;
    for (let r = 0; r < Math.min(fullData.length, 10); r++) {
      if (fullData[r].join("").toLowerCase().includes("request_no")) {
        headerRowIndex = r;
        break;
      }
    }
    if (headerRowIndex === -1) throw new Error("Requisition header not found.");

    const headers = fullData[headerRowIndex].map(h => h.toString().trim());
    const reqIdx = headers.indexOf('Request_No');

    let targetRow = -1;
    for (let i = headerRowIndex + 1; i < fullData.length; i++) {
      if (String(fullData[i][reqIdx]).trim() === String(payload.requestId).trim()) {
        targetRow = i + 1;
        break;
      }
    }
    if (targetRow === -1) throw new Error("Requisition " + payload.requestId + " not found.");

    // New JD upload (optional on edit)
    let jdUrl = '';
    if (payload.jdFile && payload.jdFile.data) {
      try {
        const folder = DriveApp.getFolderById(JD_FOLDER_ID);
        const blob = Utilities.newBlob(Utilities.base64Decode(payload.jdFile.data), payload.jdFile.mimeType, jdFileName_(payload.requestId, payload.jdFile));
        const file = folder.createFile(blob);
        try {
          file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        } catch (err) {
          console.log(err);
        }
        jdUrl = file.getUrl();
      } catch (uploadError) {
        Logger.log("JD Re-upload Error: " + uploadError.message);
      }
    }

    const updateMap = {
      'Requested_By': payload.requestedBy,
      'Department': payload.department,
      'Sub_Department': payload.subDepartment,
      'Designation': payload.title,
      'Experience_Required': payload.experience,
      'OFFERING CTC (in LPA)': payload.ctc,
      'Profile Type': payload.profileType,
      'Qualification': payload.qualification,
      'Essential_Skills': payload.specification,
      'Vacancy': payload.vacancies,
      'New_or_Replacement': payload.newOrReplacement,
      'Replacement_Of': payload.newOrReplacement === 'Replacement' ? (payload.replacementOf || '') : '',
      'Replacement_Designation': payload.newOrReplacement === 'Replacement' ? (payload.replacementDesignation || '') : '',
      'Vacancy_Approved': payload.vacancyApproved,
      'Work_Location': payload.location,
      'Urgency_Level': payload.urgency,
      'Remarks': payload.remarks
    };
    if (jdUrl !== '') updateMap['JD'] = jdUrl;

    for (let headerName in updateMap) {
      let colIdx = headers.indexOf(headerName);
      if (colIdx > -1 && updateMap[headerName] !== undefined) {
        sheet.getRange(targetRow, colIdx + 1).setValue(updateMap[headerName]);
      }
    }
    return { success: true };
  });
}

/** Generic single-field update (used by Quick Assign) */
function updateSingleField(clientAuth, payload) {
  return apiWrapper(clientAuth, (user) => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(payload.sheet);
    if (!sheet) throw new Error("Sheet '" + payload.sheet + "' not found.");

    const data = sheet.getDataRange().getValues();
    let headerRowIndex = 0;
    for (let r = 0; r < 10; r++) {
      if (data[r].join("").toLowerCase().includes("request_no")) {
        headerRowIndex = r;
        break;
      }
    }

    const headers = data[headerRowIndex].map(h => h.toString().trim());
    const idIndex = headers.indexOf(payload.idCol);
    const fieldIndex = headers.indexOf(payload.field);
    if (idIndex === -1 || fieldIndex === -1) throw new Error("Columns not found");

    for (let i = headerRowIndex + 1; i < data.length; i++) {
      if (String(data[i][idIndex]).trim() === String(payload.id).trim()) {
        sheet.getRange(i + 1, fieldIndex + 1).setValue(payload.value);
        return "Success";
      }
    }
    throw new Error("Record ID " + payload.id + " not found in " + payload.sheet);
  });
}

/** Job IDs, Titles, Departments for dropdowns (HR sees own jobs only) */
function getActiveJobsForDropdown(clientAuth) {
  return apiWrapper(clientAuth, (user) => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('FMS');
    if (!sheet) return [];

    const data = sheet.getDataRange().getValues();

    let headerRowIndex = -1;
    for (let r = 0; r < Math.min(data.length, 15); r++) {
      if (data[r].join("").toLowerCase().includes("request_no")) {
        headerRowIndex = r;
        break;
      }
    }
    if (headerRowIndex === -1) return [];

    const headers = data[headerRowIndex].map(h => h.toString().toLowerCase().trim());
    const hId = headers.indexOf('request_no');
    const hTitle = headers.indexOf('designation');
    const hDept = headers.indexOf('department');
    const hResp = headers.indexOf('requested_by');

    return data.slice(headerRowIndex + 1)
      .filter(row => {
        const reqNo = String(row[hId]).trim();
        if (!reqNo) return false;
        if (user.role === 'Admin') return true;
        const namesArray = String(row[hResp] || "").trim().split(',').map(name => name.trim());
        return namesArray.includes(user.name);
      })
      .map(row => ({
        id: String(row[hId]).trim(),
        title: hTitle > -1 ? String(row[hTitle]).trim() : 'No Title',
        dept: hDept > -1 ? String(row[hDept]).trim() : 'No Dept'
      }));
  });
}

function getActiveRequestNumbers(clientAuth) {
  return apiWrapper(clientAuth, () => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('FMS');
    if (!sheet) return [];

    const data = sheet.getDataRange().getValues();
    const headers = data[1].map(h => h.toString().toLowerCase().trim());
    const reqIdx = headers.indexOf('request_no');
    const desigIdx = headers.indexOf('designation');
    if (reqIdx === -1) return [];

    return data.slice(1)
      .filter(row => row[reqIdx])
      .map(row => ({
        id: row[reqIdx],
        label: row[reqIdx] + " - " + (row[desigIdx] || "")
      }));
  });
}

/** Sources list from 'Calling_Questions' sheet (Sources column), with fallback defaults */
function getDropdownSources() {
  const defaultSources = ["LinkedIn", "Naukri", "Indeed", "Website", "Referral", "Other"];
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Calling_Questions');
    if (!sheet) return { success: true, data: defaultSources };

    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return { success: true, data: defaultSources };

    const headers = data[0].map(h => h.toString().toLowerCase().trim());
    const sourceColIdx = headers.indexOf('sources');
    if (sourceColIdx === -1) return { success: true, data: defaultSources };

    const sources = [];
    for (let r = 1; r < data.length; r++) {
      const val = data[r][sourceColIdx];
      if (val && val.toString().trim() !== "") sources.push(val.toString().trim());
    }
    return { success: true, data: [...new Set(sources)].sort() };
  } catch (e) {
    Logger.log("Error in getDropdownSources: " + e.toString());
    return { success: true, data: defaultSources };
  }
}

/** Names from USERS sheet */
function getUsersList() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('USERS');
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  const nameIdx = data[0].indexOf('Name');
  if (nameIdx === -1) return [];

  return [...new Set(data.slice(1)
    .map(r => r[nameIdx])
    .filter(v => v && v.toString().trim() !== ""))].sort();
}

function getRequesterDropdownData() { return { success: true, data: getUsersList() }; }
function getResponsibleDropdownData() { return { success: true, data: getUsersList() }; }

/** DESIGNATIONS sheet -> unique sorted list */
function getDesignations(clientAuth) {
  return apiWrapper(clientAuth, () => {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('DESIGNATIONS');
    if (!sheet) return ["Please create DESIGNATIONS sheet"];
    const list = sheet.getDataRange().getValues().slice(1).map(r => r[0]).filter(v => v && String(v).trim() !== "");
    return [...new Set(list)].sort();
  });
}

/** Requisition form: 'Department Dropdown' sheet -> [{department, subs:[...]}]
 *  Row 1 = Departments, each column below = its Sub-Departments */
const REQ_DEPT_SHEET_NAME = 'Department Dropdown';

function getRequisitionDepartments(clientAuth) {
  return apiWrapper(clientAuth, () => {
    // Exact string pass ki gai hai sheet Name k liye taakih naming conventions na tootay! 
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Department Dropdown');
    if (!sheet) return [];
    
    // Gets value directly exactly jse ui sheet ki trha rendering kr rah.
    const data = sheet.getDataRange().getDisplayValues();
    if (!data.length) return [];

    const out = [];
    for (let c = 0; c < data[0].length; c++) {
      // Parse Dept Column Head Header (Filters specific dirty 'Undefined', Null ya Space Values ko)
      const dept = String(data[0][c] || '').trim();
      
      // Strict rule logic (Reject karenga invalid or empty or undefined string fields ki rows aur blank empty objects ki processing)
      if (!dept || dept.toLowerCase() === 'undefined' || dept.toLowerCase() === 'null') continue; 
      
      const subs = [];
      for (let r = 1; r < data.length; r++) {
        const v = String(data[r][c] || '').trim();
        // Insert Sub - DPT's logic loop parsing rule filter !
        if (v && v.toLowerCase() !== 'undefined' && subs.indexOf(v) === -1) {
           subs.push(v);
        }
      }
      // Out response JSON map
      out.push({ department: dept, subs: subs });
    }
    return out;
  });
}

/** MASTER DROPDOWNS (MOM): 'Master Dropdowns' sheet
 *  Row 1 headers: "Qualification" and "Work Location"; values listed below each header.
 *  Public (also used by the Candidate Application Form). Order = sheet order. */
const MASTER_DD_SHEET_NAME = 'Dropdowns';

function getMasterDropdowns() {
  const empty = { success: true, data: { qualifications: [], locations: [] } };
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(MASTER_DD_SHEET_NAME);
    if (!sheet) return empty;
    const data = sheet.getDataRange().getDisplayValues();
    if (!data.length) return empty;

    const headers = data[0].map(h => String(h).trim().toLowerCase());
    const colList = (prefixes) => {
      const i = headers.findIndex(h => prefixes.some(p => h.indexOf(p) === 0));
      if (i === -1) return [];
      const out = [];
      for (let r = 1; r < data.length; r++) {
        // "1. B.Pharm" -> "B.Pharm"
        const v = String(data[r][i] || '').trim().replace(/^\d+\s*[.)\-]\s*/, '');
        if (v && out.indexOf(v) === -1) out.push(v);
      }
      return out;
    };

    return {
      success: true,
      data: {
        qualifications: colList(['qualification']),
        locations: colList(['work loc', 'location'])
      }
    };
  } catch (e) {
    Logger.log('getMasterDropdowns error: ' + e.message);
    return empty;
  }
}

/** Interview venues (Offline): 'Address' sheet, Column A — Row 1 = header ("Offline"), addresses below */
const VENUE_SHEET_NAME = 'Address';

function getVenueAddresses() {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(VENUE_SHEET_NAME);
    if (!sheet || sheet.getLastRow() < 2) return { success: true, data: [] };
    const vals = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getDisplayValues();
    const out = [];
    vals.forEach(r => {
      const v = String(r[0] || '').trim();
      if (v && out.indexOf(v) === -1) out.push(v);
    });
    return { success: true, data: out };
  } catch (e) {
    Logger.log('getVenueAddresses error: ' + e.message);
    return { success: true, data: [] };
  }
}

/** Public form: job info for a Request No. */
function getJobInfoForForm(reqNo) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('FMS');
    const data = sheet.getDataRange().getValues();

    let hIdx = -1;
    for (let r = 0; r < 15; r++) {
      if (data[r].join("").toLowerCase().includes("request_no")) {
        hIdx = r;
        break;
      }
    }
    if (hIdx === -1) return null;

    const headers = data[hIdx].map(h => h.toString().toLowerCase().trim());
    const reqIdx = headers.indexOf('request_no');
    const deptIdx = headers.indexOf('department');
    const desigIdx = headers.indexOf('designation');

    const row = data.find(r => String(r[reqIdx]).trim() === String(reqNo).trim());
    if (!row) return null;

    return { dept: row[deptIdx], desig: row[desigIdx] };
  } catch (e) {
    Logger.log("Error in getJobInfoForForm: " + e.toString());
    return null;
  }
}

/** Job Posting Links hub */
function getJobPostingLinks(clientAuth) {
  return apiWrapper(clientAuth, () => {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('FMS');
    if (!sheet) return [];

    const data = sheet.getDataRange().getValues();
    let headerRowIndex = -1;
    for (let r = 0; r < Math.min(data.length, 15); r++) {
      if (data[r].join("").toLowerCase().includes("request_no")) {
        headerRowIndex = r;
        break;
      }
    }
    if (headerRowIndex === -1) return [];

    const headers = data[headerRowIndex].map(h => h.toString().trim());
    const idx = {
      reqNo: headers.indexOf('Request_No'),
      dept:  headers.indexOf('Department'),
      title: headers.indexOf('Designation'),
      link:  headers.indexOf('Form_Link')
    };

    return data.slice(headerRowIndex + 1).map(row => ({
      reqNo: row[idx.reqNo] || "-",
      dept:  row[idx.dept] || "-",
      title: row[idx.title] || "-",
      url:   (idx.link > -1 && row[idx.link]) ? row[idx.link] : (row[idx.reqNo] ? getCandidateFormLink_(row[idx.reqNo]) : "")
    })).filter(j => j.reqNo !== "-");
  });
}

/** JD Post Portal: update platforms + save Form Link */
function updatePortalStatus(clientAuth, payload) {
  return apiWrapper(clientAuth, (user) => {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('FMS');
      if (!sheet) throw new Error("Sheet 'FMS' not found!");

      const fullData = sheet.getDataRange().getValues();

      let headerRowIndex = -1;
      for (let r = 0; r < Math.min(fullData.length, 10); r++) {
        if (fullData[r].join("").toLowerCase().includes("request_no")) {
          headerRowIndex = r;
          break;
        }
      }
      if (headerRowIndex === -1) {
        throw new Error("Could not find the header row (Request_No) in the first 10 rows of the sheet.");
      }

      const headers = fullData[headerRowIndex].map(h => h.toString().toLowerCase().trim());
      const hIdIdx    = headers.indexOf('request_no');
      const colWeb    = headers.indexOf('website') + 1;
      const colNaukri = headers.indexOf('naukri') + 1;
      const colLi     = headers.indexOf('linkedin') + 1;
      const colIndeed = headers.indexOf('indeed') + 1;
      const colShine  = headers.indexOf('shine') + 1;
      const colRem2   = headers.indexOf('remarks4') + 1;
      const colForm   = headers.indexOf('form_link') + 1;

      if (hIdIdx === -1) throw new Error("Column 'Request_No' not found in the detected header row.");

      let targetSheetRow = -1;
      for (let i = headerRowIndex + 1; i < fullData.length; i++) {
        if (String(fullData[i][hIdIdx]).trim() === String(payload.id).trim()) {
          targetSheetRow = i + 1;
          break;
        }
      }
      if (targetSheetRow === -1) throw new Error("Job Requisition ID " + payload.id + " not found in data rows.");

      const p = payload.portals || {};
      if (colWeb > 0)    sheet.getRange(targetSheetRow, colWeb).setValue(p.website ? "Yes" : "No");
      if (colNaukri > 0) sheet.getRange(targetSheetRow, colNaukri).setValue(p.naukri ? "Yes" : "No");
      if (colLi > 0)     sheet.getRange(targetSheetRow, colLi).setValue(p.linkedin ? "Yes" : "No");
      if (colIndeed > 0) sheet.getRange(targetSheetRow, colIndeed).setValue(p.indeed ? "Yes" : "No");
      if (colShine > 0)  sheet.getRange(targetSheetRow, colShine).setValue(p.shine ? "Yes" : "No");
      if (colRem2 > 0)   sheet.getRange(targetSheetRow, colRem2).setValue(payload.remarks || "");
      if (colForm > 0)   sheet.getRange(targetSheetRow, colForm).setValue(getCandidateFormLink_(payload.id));

      const anyPortal = Object.keys(p).some(k => p[k]);
      return {
        success: true,
        message: "Portals updated for " + payload.id + (anyPortal ? " & form link generated" : "")
      };
    } catch (e) {
      Logger.log("Update Error: " + e.message);
      throw new Error(e.message);
    } finally {
      lock.releaseLock();
    }
  });
}

/** JD Post Portal: all applications for one Request No. with current stage + status */
function getApplicationsByRequest(clientAuth, reqNo) {
  return apiWrapper(clientAuth, (user) => {
    const want = String(reqNo || '').trim();
    if (!want) return [];

    if (user.role !== 'Admin') {
      const allowed = getAllowedRequestNos(user.name, user.role);
      if (allowed.indexOf(want) === -1) return [];
    }

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Candidate_Data');
    if (!sheet) return [];
    const lastRow = sheet.getLastRow();
    if (lastRow < 8) return [];

    const data = sheet.getRange(7, 1, lastRow - 6, sheet.getLastColumn()).getValues();
    const h = data[0].map(x => String(x).trim().toLowerCase());
    const col = n => h.indexOf(n);
    const c = {
      id: col('candidate id'), req: col('request_no'), name: col('candidate_name'),
      email: col('candidate_email'), phone: col('candidate_contact'), src: col('source'),
      ts: col('timestamp'), resume: col('resume_link'),
      screen: col('screening_status'), call: col('calling_status'),
      tech: col('final_interview_status'), mgmt: col('ceo_decision_status'),
      hr: col('hr_decision_status'), fin: col('final_status')
    };
    const v = (r, i) => (i > -1 ? String(r[i] == null ? '' : r[i]).trim() : '');
    const tz = Session.getScriptTimeZone();
    const out = [];

    for (let i = 1; i < data.length; i++) {
      const r = data[i];
      if (v(r, c.req) !== want) continue;

      const fin = v(r, c.fin), hr = v(r, c.hr), mg = v(r, c.mgmt);
      const te = v(r, c.tech), ca = v(r, c.call), sc = v(r, c.screen);

      let stage, status;
      if (fin)      { stage = 'Final Discussion';     status = fin; }
      else if (hr)  { stage = 'HR Interview';         status = hr; }
      else if (mg)  { stage = 'Management Interview'; status = mg; }
      else if (te)  { stage = 'Technical Interview';  status = te; }
      else if (ca)  { stage = 'Calling';              status = ca; }
      else if (sc)  { stage = 'Screening';            status = sc; }
      else          { stage = 'Screening';            status = 'New Application'; }
      if (sc === 'Rejected' && ['Hired', 'Joined', 'Offer Accepted'].indexOf(fin) === -1) status = 'Rejected';

      const ts = c.ts > -1 ? r[c.ts] : '';
      out.push({
        id: v(r, c.id), name: v(r, c.name), email: v(r, c.email), phone: v(r, c.phone),
        source: v(r, c.src), resume: v(r, c.resume), stage: stage, status: status,
        applied: (ts instanceof Date) ? Utilities.formatDate(ts, tz, 'dd MMM yyyy') : String(ts || '')
      });
    }
    return out.reverse();
  });
}

/** Screening: total candidates applied per Request No. (all stages) */
function getApplicantCountsByRequest(clientAuth) {
  return apiWrapper(clientAuth, () => {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Candidate_Data');
    if (!sheet) return {};
    const lastRow = sheet.getLastRow();
    if (lastRow < 8) return {};

    const headers = sheet.getRange(7, 1, 1, sheet.getLastColumn()).getValues()[0]
      .map(h => String(h).trim().toLowerCase());
    const reqIdx = headers.indexOf('request_no');
    if (reqIdx === -1) return {};

    const counts = {};
    sheet.getRange(8, reqIdx + 1, lastRow - 7, 1).getValues().forEach(r => {
      const k = String(r[0] || '').trim();
      if (k) counts[k] = (counts[k] || 0) + 1;
    });
    return counts;
  });
}


// ============================================================================
// 4. CANDIDATES — APPLICATION FORM, MANUAL ENTRY, SCREENING & PIPELINE
// ============================================================================

/** Public Candidate Application Form submission */
function processPublicCandidateSubmission(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const mainSheet = ss.getSheetByName('Candidate_Data');
    const now = new Date();
    if (!mainSheet) throw new Error("Main sheet 'Candidate_Data' not found.");

    // 1. Unique Candidate ID
    const lastRow = mainSheet.getLastRow();
    let nextIdNumber = 1;
    if (lastRow >= 8) {
      const lastIdValue = mainSheet.getRange(lastRow, 1).getValue().toString();
      if (lastIdValue.indexOf("-") !== -1) {
        const lastNumber = parseInt(lastIdValue.split("-")[1]);
        if (!isNaN(lastNumber)) nextIdNumber = lastNumber + 1;
      }
    }
    const generatedId = "CAN-" + String(nextIdNumber).padStart(4, '0');

    // 2. Resume upload
    let resumeUrl = "";
    if (data.fileData) {
      try {
        const bytes = Utilities.base64Decode(data.fileData);
        const blob = Utilities.newBlob(bytes, data.mimeType, `RESUME_${generatedId}_${data.name.replace(/\s+/g, '_')}` + (data.mimeType === 'application/pdf' ? '.pdf' : data.mimeType === 'application/msword' ? '.doc' : '.docx'));
        const file = DriveApp.getFolderById(RESUME_FOLDER_ID).createFile(blob);
        try {
          file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        } catch (err) {
          console.log(err);
        }
        resumeUrl = file.getUrl();
      } catch (err) { resumeUrl = "Upload Failed: " + err.message; }
    }

    // 3. Save row (keys normalised: lowercase, alphanumeric only)
    const mainHeaders = mainSheet.getRange(7, 1, 1, mainSheet.getLastColumn()).getValues()[0];
    const cDataMap = {
      "candidateid":                      generatedId,
      "requestno":                        data.requestNo,
      "timestamp":                        now,
      "candidatename":                    data.name,
      "candidateemail":                   data.email,
      "candidatecontact":                 data.phone,
      "source":                           data.source || "Direct Application",
      "referredbyname":                   data.referrerName || "N/A",
      "referredbyemail":                  data.referrerEmail || "N/A",
      "resumelink":                       resumeUrl,
      "department":                       data.dept,
      "designation":                      data.desig,
      "currentlocation":                  data.loc,
      "age":                              data.age,
      "qualification":                    data.qual,
      "totalexperience":                  data.exp,
      "currentstatusemployedunemployed":  data.status,
      "ifemployednoticeperiodtime":       data.notice,
      "reasonforjobchange":               data.reasonJobChange || "",
      "currentctc":                       data.cctc,
      "expectedctc":                      data.ectc,
      "createddate":                      now,
      "screeningstatus":                  "New Application"
    };

    const mainRowValues = mainHeaders.map(h => {
      const cleanH = h.toString().toLowerCase().replace(/[^a-z0-9]/g, "");
      return cDataMap[cleanH] !== undefined ? cDataMap[cleanH] : "";
    });
    mainSheet.appendRow(mainRowValues);

    return { success: true, message: "Application Submitted! ID: " + generatedId };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

/** Manual Candidate Entry (auto-shortlisted -> Calling) */
function saveDetailedLead(clientAuth, data) {
  return apiWrapper(clientAuth, (user) => {
    const lock = LockService.getScriptLock();
    try {
      lock.waitLock(20000);
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const candDataSheet = ss.getSheetByName('Candidate_Data');
      const leadMaster = ss.getSheetByName('LEAD_MASTER');
      const now = new Date();
      if (!candDataSheet) throw new Error("Sheet 'Candidate_Data' not found!");

      // 1. Candidate ID
      const lastRowInB = candDataSheet.getRange("B:B").getValues().filter(String).length;
      const nextIdNumber = (lastRowInB > 0) ? lastRowInB : 1;
      const generatedCandId = "CAN-" + String(nextIdNumber).padStart(4, '0');

      // 2. Resume upload (Advanced Drive Service)
      let resumeUrl = "";
      if (data.fileData) {
        try {
          const bytes = Utilities.base64Decode(data.fileData);
          const blob = Utilities.newBlob(bytes, data.mimeType, `RESUME_${data.name.replace(/\s+/g, '_')}_${data.fileName}`);
          const fileMetadata = { name: blob.getName(), parents: [RESUME_FOLDER_ID] };
          const file = Drive.Files.create(fileMetadata, blob);
          Drive.Permissions.create({ role: 'reader', type: 'anyone' }, file.id);
          resumeUrl = `https://drive.google.com/uc?id=${file.id}&export=view`;
        } catch (uploadError) {
          Logger.log("Drive Upload Error: " + uploadError.message);
        }
      }

      // 3. Data map
      const cDataMap = {
        "candidateid":                      generatedCandId,
        "requestno":                        data.requestNo,
        "timestamp":                        now,
        "candidatename":                    data.name,
        "candidateemail":                   data.email,
        "candidatecontact":                 data.phone,
        "source":                           data.source,
        "referredbyname":                   data.referrerName  || "N/A",
        "referredbyemail":                  data.referrerEmail || "N/A",
        "resumelink":                       resumeUrl,
        "department":                       data.dept,
        "designation":                      data.desig,
        "currentlocation":                  data.loc,
        "age":                              data.age,
        "qualification":                    data.qual,
        "totalexperience":                  data.exp,
        "currentstatusemployedunemployed":  data.status,
        "ifemployednoticeperiodtime":       data.notice,
        "currentctc":                       data.cctc,
        "expectedctc":                      data.ectc,
        "createddate":                      data.date || now,
        "screeningstatus":                  "Shortlisted",
        "screeningremarks":                 data.remarks || "Manual Entry",
        "screenedby":                       user.name
      };

      // 4. Header row (Row 7) + next empty row by Column B
      const headerRowIndex = 6;
      const targetHeaders = candDataSheet.getRange(headerRowIndex + 1, 1, 1, candDataSheet.getLastColumn()).getValues()[0];
      const colBValues = candDataSheet.getRange("B:B").getValues();
      let targetRow = headerRowIndex + 2;
      for (let i = colBValues.length - 1; i >= headerRowIndex; i--) {
        if (colBValues[i][0] !== "") {
          targetRow = i + 2;
          break;
        }
      }

      // 5. Write only mapped columns (protects Planned/Actual formulas)
      targetHeaders.forEach((hName, index) => {
        const cleanHeader = hName.toString().toLowerCase().replace(/[^a-z0-9]/g, "");
        if (cDataMap[cleanHeader] !== undefined) {
          candDataSheet.getRange(targetRow, index + 1).setValue(cDataMap[cleanHeader]);
        }
      });

      // 6. LEAD_MASTER
      if (leadMaster) {
        leadMaster.appendRow([
          generatedCandId, data.requestNo, data.name, data.email, data.phone,
          data.source, 'Calling', 0, 'Active', 'Manual Add', now
        ]);
      }

      return { success: true, message: "Candidate added and moved to Calling stage." };
    } catch (e) {
      Logger.log("Save Error: " + e.toString());
      throw e;
    } finally {
      lock.releaseLock();
    }
  });
}

/** Edited candidate from Pre-Screening -> Shortlisted */
function saveEditedAndShortlistedLead(clientAuth, data) {
  return apiWrapper(clientAuth, (user) => {
    const lock = LockService.getScriptLock();
    try {
      lock.waitLock(20000);
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const candDataSheet = ss.getSheetByName('Candidate_Data');
      const leadMaster = ss.getSheetByName('LEAD_MASTER');
      const masterSheet = ss.getSheetByName('Master Job Application');
      const now = new Date();
      if (!candDataSheet || !masterSheet) throw new Error("Required sheets not found.");

      // 1. Resume (new upload or keep existing)
      let resumeUrl = data.existingResume || "";
      if (data.fileData) {
        try {
          const blob = Utilities.newBlob(Utilities.base64Decode(data.fileData), data.mimeType, `RESUME_${data.name.replace(/\s+/g, '_')}`);
          const file = DriveApp.getFolderById(RESUME_FOLDER_ID).createFile(blob);
          try {
            file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
          } catch (err) {
            console.log(err);
          }
          resumeUrl = file.getUrl();
        } catch (e) { Logger.log("Upload error: " + e.message); }
      }

      // 2. Data map
      const cDataMap = {
        "requestno":                        data.requestNo,
        "timestamp":                        now,
        "candidatename":                    data.name,
        "candidateemail":                   data.email,
        "candidatecontact":                 data.phone,
        "source":                           data.source,
        "referredbyname":                   data.referrerName  || "N/A",
        "referredbyemail":                  data.referrerEmail || "N/A",
        "resumelink":                       resumeUrl,
        "department":                       data.dept,
        "designation":                      data.desig,
        "currentlocation":                  data.loc,
        "age":                              data.age,
        "qualification":                    data.qual,
        "totalexperience":                  data.exp,
        "currentstatusemployedunemployed":  data.status,
        "ifemployednoticeperiodtime":       data.notice,
        "currentctc":                       data.cctc,
        "expectedctc":                      data.ectc,
        "createddate":                      data.date || now,
        "screeningstatus":                  "Shortlisted",
        "screeningremarks":                 data.remarks || "Edited & Shortlisted",
        "screenedby":                       user.name
      };

      // 3. Write to Candidate_Data
      const fullRange = candDataSheet.getDataRange().getValues();
      let hIdx = 6;
      for (let r = 0; r < 15; r++) {
        if (fullRange[r].join("").toLowerCase().includes("request_no")) { hIdx = r; break; }
      }

      const headers = fullRange[hIdx];
      let targetRow = candDataSheet.getLastRow() + 1;
      const colB = candDataSheet.getRange("B:B").getValues();
      for (let i = colB.length - 1; i >= hIdx; i--) {
        if (colB[i][0] !== "") { targetRow = i + 2; break; }
      }

      headers.forEach((hName, i) => {
        const col = i + 1;
        if (col === 1) return; // Protect Col A
        const cleanH = hName.toString().toLowerCase().replace(/[^a-z0-9]/g, "");
        if (cDataMap[cleanH] !== undefined) {
          candDataSheet.getRange(targetRow, col).setValue(cDataMap[cleanH]);
        }
      });

      // 4. Master Job Application -> Shortlisted
      if (data.rowId && data.rowId.includes('-')) {
        const mRow = parseInt(data.rowId.split('-')[1]);
        const mHeaders = masterSheet.getRange(1, 1, 1, masterSheet.getLastColumn()).getValues()[0].map(h => h.toString().toLowerCase().trim());
        const statCol = mHeaders.indexOf('status') + 1;
        const linkCol = mHeaders.indexOf('link job id') + 1;
        if (statCol > 0) masterSheet.getRange(mRow, statCol).setValue("Shortlisted");
        if (linkCol > 0) masterSheet.getRange(mRow, linkCol).setValue(data.requestNo);
      }

      // 5. LEAD_MASTER
      SpreadsheetApp.flush();
      const candId = candDataSheet.getRange(targetRow, 1).getValue() || `AUTO-${targetRow}`;
      if (leadMaster) {
        leadMaster.appendRow([
          candId, data.requestNo, data.name, data.email, data.phone,
          data.source, 'Calling', 0, 'Active', 'Edited & Shortlisted', now
        ]);
      }

      return { success: true, message: "Candidate Shortlisted Successfully" };
    } catch (e) {
      return { success: false, message: e.toString() };
    } finally {
      lock.releaseLock();
    }
  });
}

function createLead(clientAuth, payload) {
  return apiWrapper(clientAuth, (user) => {
    const lock = LockService.getScriptLock();
    lock.waitLock(5000);
    try {
      const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('LEAD_MASTER');
      const leadId = 'LD-' + Utilities.getUuid().split('-')[0].toUpperCase();
      sheet.appendRow([
        leadId, payload.jobId, payload.name, payload.email, payload.phone,
        payload.source, 'Screening', 0, 'Active', 'Created', new Date()
      ]);
      clearCache();
      return leadId;
    } finally {
      lock.releaseLock();
    }
  });
}

/** SCREENING — Active Leads tab (New Application / empty status) */
function getCandidatesByPlatform(clientAuth, platform) {
  return apiWrapper(clientAuth, (user) => {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Candidate_Data');
    if (!sheet) throw new Error("Sheet 'Candidate_Data' not found.");

    const allowedReqs = getAllowedRequestNos(user.name, user.role);
    const lastRow = sheet.getLastRow();
    if (lastRow < 8) return [];

    const data = sheet.getRange(7, 1, lastRow - 6, sheet.getLastColumn()).getValues();
    const headers = data[0];
    const idx = screeningColumnIndex_(headers);

    let result = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const status = String(row[idx.screenStat] || "").trim();
      const reqNo = String(row[idx.reqNo] || "").trim();

      if (status !== 'New Application' && status !== '') continue;
      if (user.role !== 'Admin' && !allowedReqs.includes(reqNo)) continue;

      const rowSource = String(row[idx.source] || "").toLowerCase();
      if (platform !== 'All') {
        if (platform === 'Other') {
          if (['linkedin', 'naukri', 'indeed'].some(s => rowSource.includes(s))) continue;
        } else if (!rowSource.includes(String(platform).toLowerCase())) {
          continue;
        }
      }

      result.push(screeningRowObject_(headers, row, idx, reqNo));
    }
    return JSON.parse(JSON.stringify(result.reverse()));
  });
}

/** SCREENING — Pipeline tab (status strictly 'Pipeline') */
function getPipelineCandidates(clientAuth, targetName) {
  return apiWrapper(clientAuth, (user) => {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Candidate_Data');
    if (!sheet) return [];

    let effectiveName = user.name;
    let effectiveRole = user.role;
    if (user.role === 'Admin' && targetName && targetName !== 'All') {
      effectiveName = targetName;
      effectiveRole = 'HR';
    }

    const allowedReqs = getAllowedRequestNos(effectiveName, effectiveRole);
    const lastRow = sheet.getLastRow();
    if (lastRow < 8) return [];

    const data = sheet.getRange(7, 1, lastRow - 6, sheet.getLastColumn()).getValues();
    const headers = data[0];
    const idx = screeningColumnIndex_(headers);

    let result = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const status = String(row[idx.screenStat] || "").trim();
      const reqNo = String(row[idx.reqNo] || "").trim();

      if (status !== 'Pipeline') continue;
      if (effectiveRole !== 'Admin' && !allowedReqs.includes(reqNo)) continue;

      result.push(screeningRowObject_(headers, row, idx, reqNo));
    }
    return JSON.parse(JSON.stringify(result.reverse()));
  });
}

/** Shared: column indexes for the Screening tables */
function screeningColumnIndex_(headers) {
  const normalizedHeaders = headers.map(h => h.toString().toLowerCase().trim().replace(/[^a-z0-9]/g, "_"));
  const getColIndex = (name) => {
    let i = headers.indexOf(name);
    if (i !== -1) return i;
    const normName = name.toLowerCase().trim().replace(/[^a-z0-9]/g, "_");
    i = normalizedHeaders.indexOf(normName);
    if (i !== -1) return i;
    return normalizedHeaders.findIndex(h => h.includes(normName));
  };
  return {
    id:         getColIndex('Candidate ID'),
    reqNo:      getColIndex('Request_No'),
    name:       getColIndex('Candidate_Name'),
    email:      getColIndex('Candidate_email'),
    phone:      getColIndex('Candidate_Contact'),
    source:     getColIndex('Source'),
    dept:       getColIndex('Department'),
    desig:      getColIndex('Designation'),
    exp:        getColIndex('Total_experience'),
    resume:     getColIndex('Resume_Link'),
    screenStat: getColIndex('Screening_Status')
  };
}

/** Shared: one Screening row -> object (RawData has every column) */
function screeningRowObject_(headers, row, idx, reqNo) {
  const rawData = {};
  headers.forEach((header, colIdx) => { rawData[header] = row[colIdx]; });
  rawData["Request_No"] = reqNo;

  return {
    Lead_ID: String(row[idx.id]),
    Request_No: reqNo,
    Name: row[idx.name] || "Unknown",
    Phone: row[idx.phone] || "---",
    Email: row[idx.email] || "---",
    Department: row[idx.dept] || "---",
    Source: row[idx.source] || "Direct",
    Experience: row[idx.exp] || "0",
    ResumeLink: row[idx.resume] || "",
    RawData: rawData
  };
}

/** SCREENING decision: Shortlist / Reject / Pipeline */
function processPreScreeningDecision(clientAuth, payload) {
  return apiWrapper(clientAuth, (user) => {
    const lock = LockService.getScriptLock();
    try {
      lock.waitLock(10000);
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const leadMaster = ss.getSheetByName('LEAD_MASTER');
      const now = new Date();

      const success = updateRowByHeaderName('Candidate_Data', 'Candidate ID', payload.rowId, {
        'Request_No': payload.jobId,
        'Screening_Status': payload.decision,
        'Screening_Remarks': payload.remarks || "",
        'Screened_By': user.name,
        'Actual4': now
      });
      if (!success) throw new Error("Could not find Candidate ID: " + payload.rowId + " in Candidate_Data sheet.");

      // Shortlisted -> LEAD_MASTER (Calling)
      if (payload.decision === 'Shortlisted' && leadMaster) {
        const raw = payload.raw || {};
        const lmData = leadMaster.getDataRange().getValues();
        const lmIdIdx = lmData[0].indexOf('Lead_ID');
        let existsInLm = false;

        if (lmIdIdx !== -1) {
          for (let i = 1; i < lmData.length; i++) {
            if (String(lmData[i][lmIdIdx]).trim() === String(payload.rowId).trim()) {
              existsInLm = true;
              break;
            }
          }
        }

        if (!existsInLm) {
          leadMaster.appendRow([
            payload.rowId, payload.jobId,
            raw['Candidate_Name'] || "", raw['Candidate_email'] || "", raw['Candidate_Contact'] || "",
            raw['Source'] || "Direct", 'Calling', 0, 'Active', 'Shortlisted from Pre-Screening', now
          ]);
        } else {
          updateRowByHeaderName('LEAD_MASTER', 'Lead_ID', payload.rowId, {
            'Current_Stage': 'Calling',
            'Status': 'Active',
            'LastAction': 'Re-Shortlisted from Pre-Screening',
            'Timestamp': now
          });
        }
      }

      return { success: true, message: `Successfully marked candidate as ${payload.decision}.` };
    } catch (e) {
      return { success: false, message: e.toString() };
    } finally {
      lock.releaseLock();
    }
  });
}

function forwardPipelineCandidate(clientAuth, candidateId) {
  return apiWrapper(clientAuth, (user) => {
    updateRowByHeaderName('Master Job Application', 'Candidate_ID', candidateId, { 'Status': 'Shortlisted' });
    updateRowByHeaderName('LEAD_MASTER', 'Lead_ID', candidateId, {
      'Current_Stage': 'Calling',
      'LastAction': 'Forwarded from Pipeline by ' + user.name,
      'Timestamp': new Date()
    });
    return { success: true, message: "Candidate forwarded to Calling stage." };
  });
}

function shortlistPipelineCandidate(clientAuth, payload) {
  return apiWrapper(clientAuth, (user) => {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      updateRowByHeaderName('Candidate_Data', 'Candidate ID', payload.candidateId, {
        'Screening_Status':  'Shortlisted',
        'Screening_Remarks': payload.remarks || 'Promoted from Pipeline',
        'Screened_By':       user.name
      });

      const leadSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('LEAD_MASTER');
      const lData = leadSheet.getDataRange().getValues();
      const idIdx = lData[0].indexOf('Lead_ID');

      let existsInLead = false;
      for (let i = 1; i < lData.length; i++) {
        if (String(lData[i][idIdx]).trim() === String(payload.candidateId).trim()) {
          existsInLead = true;
          break;
        }
      }

      if (existsInLead) {
        updateRowByHeaderName('LEAD_MASTER', 'Lead_ID', payload.candidateId, {
          'Current_Stage': 'Calling',
          'Status':        'Active',
          'LastAction':    'Promoted from Pipeline by ' + user.name,
          'Timestamp':     new Date()
        });
      } else {
        leadSheet.appendRow([
          payload.candidateId, payload.jobId, payload.name, payload.email, payload.phone, payload.source,
          'Calling', 0, 'Active', 'Promoted from Pipeline by ' + user.name, new Date()
        ]);
      }
      return { success: true, message: payload.name + ' shortlisted and moved to Calling.' };
    } finally {
      lock.releaseLock();
    }
  });
}

function rejectPipelineCandidate(clientAuth, payload) {
  return apiWrapper(clientAuth, (user) => {
    updateRowByHeaderName('Candidate_Data', 'Candidate ID', payload.candidateId, {
      'Screening_Status':  'Rejected',
      'Screening_Remarks': payload.remarks || 'Rejected from Pipeline',
      'Screened_By':       user.name
    });
    return { success: true, message: payload.name + ' rejected.' };
  });
}

function getCandidateTechnicalAnswers(clientAuth, candidateId) {
  return apiWrapper(clientAuth, () => {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('TECHNICAL_ANSWERS');
    if (!sheet) return [];

    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const idIdx = headers.indexOf('Candidate_ID');
    const qIdx = headers.indexOf('Question');
    const aIdx = headers.indexOf('Answer');

    return data.slice(1)
      .filter(row => String(row[idIdx]).trim() === String(candidateId).trim())
      .map(row => ({ question: row[qIdx], answer: row[aIdx] }));
  });
}

function getDomainQuestionsData() {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('DOMAIN_MASTER');
    if (!sheet) return [];
    return sheet.getDataRange().getValues().slice(1).map(row => ({
      domain: row[0],
      question: row[1],
      type: row[2] || 'Text',
      options: row[3] ? row[3].split('\n').map(s => s.trim()).filter(s => s !== "") : [],
      required: String(row[4]).toLowerCase() === 'yes'
    }));
  } catch (e) {
    return [];
  }
}


// ============================================================================
// 5. CALLING (MOM: status-based, no score / follow-up)
// ============================================================================

/** Calling list: Shortlisted in Screening and not yet Approved/Rejected in Calling */
function getLeads(clientAuth, stage, targetName) {
  return apiWrapper(clientAuth, (user) => {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Candidate_Data');
    if (!sheet) return [];

    let effectiveName = user.name;
    let effectiveRole = user.role;
    if (user.role === 'Admin' && targetName && targetName !== 'All') {
      effectiveName = targetName;
      effectiveRole = 'HR';
    }

    const allowedReqs = getAllowedRequestNos(effectiveName, effectiveRole);
    const lastRow = sheet.getLastRow();
    if (lastRow < 7) return [];

    const data = sheet.getRange(7, 1, lastRow - 6, sheet.getLastColumn()).getValues();
    const headers = data[0].map(h => h.toString().trim().toLowerCase());
    const idx = {
      id: headers.indexOf('candidate id'),
      reqNo: headers.indexOf('request_no'),
      name: headers.indexOf('candidate_name'),
      status: headers.indexOf('calling_status'),
      screen: headers.indexOf('screening_status'),
      resume: headers.indexOf('resume_link'),
      pos: headers.indexOf('designation')
    };

    let result = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const currentReqNo = String(row[idx.reqNo]).trim();
      if (effectiveRole !== 'Admin' && !allowedReqs.includes(currentReqNo)) continue;

      const sStat = String(row[idx.screen]).trim();
      const cStat = String(row[idx.status]).trim();

      if (stage === 'Calling' && sStat === 'Shortlisted' && cStat !== 'Approved' && cStat !== 'Rejected') {
        result.push({
          Lead_ID: String(row[idx.id]),
          Name: row[idx.name],
          Status: cStat || "Pending",
          Request_No: currentReqNo,
          FullDetails: { Position: row[idx.pos], ResumeLink: row[idx.resume] }
        });
      }
    }
    return JSON.parse(JSON.stringify(result.reverse()));
  });
}

function getCallingQuestions(clientAuth) {
  return apiWrapper(clientAuth, () => {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Calling_Questions');
    if (!sheet) return [];
    return sheet.getDataRange().getValues().slice(1).map(r => ({ id: r[0], text: r[1] })).slice(0, 5);
  });
}

/**
 * Call Connected  -> decision required: Shortlist (Technical) / Pipeline (back to Screening) / Reject
 * Not Answered / Call Later -> stays pending in Calling
 * Not Interested / Wrong Number -> Rejected
 */
function submitCallResult(clientAuth, payload) {
  return apiWrapper(clientAuth, (user) => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const now = new Date();
    const callStatus = String(payload.callStatus || payload.outcome || '').trim();
    const decision = String(payload.decision || '').trim();
    if (!callStatus) throw new Error('Call status is required.');

    let callingStatus = callStatus;
    let stage = 'Calling';
    let leadStatus = 'Active';
    let screening = null;
    let label = callStatus;

    if (callStatus === 'Call Connected') {
      if (decision === 'Shortlist') {
        callingStatus = 'Approved'; stage = 'Technical Interview'; label = 'Shortlisted';
      } else if (decision === 'Reject') {
        callingStatus = 'Rejected'; stage = 'Rejected'; leadStatus = 'Inactive'; screening = 'Rejected'; label = 'Rejected';
      } else if (decision === 'Pipeline') {
        callingStatus = 'Pipeline'; stage = 'Pipeline'; screening = 'Pipeline'; label = 'Moved to Pipeline';
      } else {
        throw new Error('Please choose Shortlist, Pipeline or Reject for a connected call.');
      }
    } else if (callStatus === 'Not Interested' || callStatus === 'Wrong Number') {
      stage = 'Rejected'; leadStatus = 'Inactive'; screening = 'Rejected';
    }

    const upd = {
      'Calling_Status': callingStatus,
      'Actual5': now,
      'Calling_Remark': payload.remarks || '',
      'Caller_Name': user.name
    };
    if (callingStatus === 'Approved') upd['Assignment_Status'] = 'Skipped';
    if (screening) upd['Screening_Status'] = screening;

    if (!updateRowByHeaderName('Candidate_Data', 'Candidate ID', payload.candidateId, upd)) {
      throw new Error('Could not find Candidate ID to update.');
    }

    updateRowByHeaderName('LEAD_MASTER', 'Lead_ID', payload.candidateId, {
      'Current_Stage': stage,
      'Status': leadStatus,
      'LastAction': 'Calling: ' + label,
      'Timestamp': now
    });

    const hs = ss.getSheetByName('CALL_HISTORY');
    if (hs) {
      hs.appendRow([
        'HIST-' + Utilities.getUuid().split('-')[0].toUpperCase(),
        payload.candidateId,
        payload.candidateName || '',
        (callingStatus === 'Approved' || callingStatus === 'Rejected' || callingStatus === 'Pipeline') ? callingStatus : callStatus,
        '-',
        '-',
        payload.remarks || '',
        user.name,
        now
      ]);
    }
    return { success: true, message: 'Call updated: ' + label };
  });
}

function getCallHistory(clientAuth, candidateId) {
  return apiWrapper(clientAuth, () => {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('CALL_HISTORY');
    if (!sheet) return [];

    const data = sheet.getDataRange().getValues();
    const headers = data[0].map(h => h.toString().trim());
    const idIdx = headers.indexOf('Candidate_ID');

    return data.slice(1)
      .filter(row => String(row[idIdx]).trim() === String(candidateId).trim())
      .map(row => {
        let ts = row[headers.indexOf('Timestamp')];
        let formattedDate = ts instanceof Date ? ts.toLocaleString('en-GB', { day: '2-digit', month: 'short', hour: '2-digit', minute: '2-digit' }) : ts;
        return {
          outcome: row[headers.indexOf('Outcome')],
          score: row[headers.indexOf('Total_Score')],
          remarks: row[headers.indexOf('Remarks')],
          caller: row[headers.indexOf('Caller')],
          time: formattedDate
        };
      }).reverse();
  });
}

/** Call volume per day (current month) + Planned vs Actual */
function getDailyCallStats(clientAuth, targetName) {
  return apiWrapper(clientAuth, (user) => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const historySheet = ss.getSheetByName('CALL_HISTORY');
    const candSheet = ss.getSheetByName('Candidate_Data');
    if (!candSheet) return {};

    let effectiveName = targetName || user.name;
    let effectiveRole = user.role;
    if (user.role === 'Admin' && targetName && targetName !== 'All') effectiveRole = 'HR';
    const allowedReqs = getAllowedRequestNos(effectiveName, effectiveRole);

    const lastRow = candSheet.getLastRow();
    const cData = lastRow > 7 ? candSheet.getRange(7, 1, lastRow - 6, candSheet.getLastColumn()).getValues() : [];
    const cHeaders = cData.length > 0 ? cData[0].map(h => h.toString().toLowerCase().trim()) : [];
    const reqNoIdx = cHeaders.indexOf('request_no');
    const pDateIdx = cHeaders.indexOf('planned5');
    const aDateIdx = cHeaders.indexOf('actual5');

    const hData = historySheet ? historySheet.getDataRange().getValues() : [];
    const hHeaders = hData.length > 0 ? hData[0].map(h => h.toString().toLowerCase().trim()) : [];
    const tsIdx = hHeaders.indexOf('timestamp');
    const callerIdx = hHeaders.indexOf('caller');
    const outcomeIdx = hHeaders.indexOf('outcome');

    const now = new Date();
    const curMonth = now.getMonth();
    const daysInMonth = new Date(now.getFullYear(), curMonth + 1, 0).getDate();

    const showAll = (user.role === 'Admin' && (!targetName || targetName === 'All'));
    const filterName = (user.role === 'Admin' && targetName && targetName !== 'All') ? targetName : user.name;

    const stats = {};
    const cats = ["Shortlist", "Call Later", "Did Not Pick", "Reject", "Not Interested", "Wrong Number", "Planned", "Actual"];
    for (let i = 1; i <= daysInMonth; i++) {
      stats[i] = {};
      cats.forEach(c => stats[i][c] = 0);
    }

    // Planned vs Actual
    if (cData.length > 1) {
      cData.slice(1).forEach(row => {
        const rowReqNo = String(row[reqNoIdx] || "").trim();
        if (showAll || allowedReqs.includes(rowReqNo)) {
          const pDate = row[pDateIdx];
          const aDate = row[aDateIdx];
          if (pDate instanceof Date && pDate.getMonth() === curMonth) stats[pDate.getDate()]['Planned']++;
          if (aDate instanceof Date && aDate.getMonth() === curMonth) stats[aDate.getDate()]['Actual']++;
        }
      });
    }

    // Call outcomes
    if (hData.length > 1) {
      hData.slice(1).forEach(row => {
        const ts = new Date(row[tsIdx]);
        const caller = String(row[callerIdx] || "").trim();
        if ((showAll || caller === filterName) && ts.getMonth() === curMonth) {
          let outcome = String(row[outcomeIdx] || "").trim();
          if (outcome === "Connected" || outcome === "Shortlist" || outcome === "Approved") outcome = "Shortlist";
          else if (outcome === "Call Later(Follow up)" || outcome === "Call Later") outcome = "Call Later";
          else if (outcome === "Not Picked" || outcome === "Did Not Pick" || outcome === "Not Answered") outcome = "Did Not Pick";
          else if (outcome === "Reject" || outcome === "Rejected") outcome = "Reject";

          if (stats[ts.getDate()] && cats.includes(outcome)) stats[ts.getDate()][outcome]++;
        }
      });
    }
    return stats;
  });
}


// ============================================================================
// 6. TECHNICAL INTERVIEW (sheet columns: Final_...)
// ============================================================================

/** Calling Approved -> Technical Interview */
function getFinalInterviewLeads(clientAuth, targetName) {
  return apiWrapper(clientAuth, (user) => {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Candidate_Data');
    if (!sheet) return [];

    let effectiveRole = user.role;
    if (user.role === 'Admin' && targetName && targetName !== 'All') effectiveRole = 'HR';
    const allowedReqs = getAllowedRequestNos(targetName || user.name, effectiveRole);

    const lastRow = sheet.getLastRow();
    if (lastRow < 8) return [];

    const data = sheet.getRange(7, 1, lastRow - 6, sheet.getLastColumn()).getValues();
    const headers = data[0].map(h => h.toString().trim().toLowerCase());
    const idx = {
      id: headers.indexOf('candidate id'),
      reqNo: headers.indexOf('request_no'),
      name: headers.indexOf('candidate_name'),
      callStat: headers.indexOf('calling_status'),
      schStat: headers.indexOf('final_schedule_status'),
      fDate: headers.indexOf('final_interview_date'),
      finStat: headers.indexOf('final_interview_status'),
      pos: headers.indexOf('designation')
    };

    let result = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (effectiveRole !== 'Admin' && !allowedReqs.includes(String(row[idx.reqNo]))) continue;

      const callingApproved = String(row[idx.callStat]).trim() === 'Approved';
      const techVerdict = String(row[idx.finStat]).trim();

      if (callingApproved && (techVerdict === "" || techVerdict === "Pending" || techVerdict === "On-Hold" || techVerdict === "Pipeline")) {
        result.push({
          Lead_ID: String(row[idx.id]),
          Name: row[idx.name],
          Position: row[idx.pos] || "-",
          ScheduleStatus: String(row[idx.schStat]).trim() || "Pending",
          DecisionStatus: techVerdict || "Awaiting Decision",
          InterviewDate: row[idx.fDate] ? new Date(row[idx.fDate]).toLocaleString('en-GB', { day: '2-digit', month: 'short', hour: '2-digit', minute: '2-digit' }) : "Not Set",
          Request_No: String(row[idx.reqNo])
        });
      }
    }
    return JSON.parse(JSON.stringify(result.reverse()));
  });
}

function scheduleFinalInterview(clientAuth, payload) {
  return apiWrapper(clientAuth, (user) => {
    const candInfo = getCandidateBasicInfo(payload.candidateId);
    const times = getScheduleTimes(payload.date, 60);
    const isOffline = (payload.mode === 'offline');
    let meetLink = "";
    let location = "";

    try {
      const res = createInterviewEvent_('Technical Interview', candInfo, payload, times, isOffline);
      meetLink = res.meetLink;
      location = res.location;

      hrSendMail_({
        to: candInfo.email,
        subject: `Technical Interview Invitation - ${candInfo.name} | NavaBharath`,
        htmlBody: hrInterviewInviteEmail_('Technical Interview', candInfo, times, payload, isOffline, location, meetLink)
      });
    } catch (e) {
      throw new Error("Calendar/Email Error: " + e.message);
    }

    updateRowByHeaderName('Candidate_Data', 'Candidate ID', payload.candidateId, {
      'Final_Schedule_Status': 'Done',
      'Final_Interview_Date': payload.date,
      'Panel_Name': payload.panel,
      'Final_Interview_Link': isOffline ? "Offline: " + location : meetLink,
      'Final_Schedule_Remarks': payload.remarks
    });

    return { success: true, message: "Technical Interview scheduled & invite sent!" };
  });
}

function submitFinalInterviewDecision(clientAuth, payload) {
  return apiWrapper(clientAuth, (user) => {
    const candInfo = getCandidateBasicInfo(payload.candidateId);
    const status = payload.status;

    let nextStage = 'Technical Interview';
    let isInactive = false;
    if (status === 'Selected') {
      nextStage = 'Management Interview';
    } else if (status === 'Rejected') {
      nextStage = 'Rejected';
      isInactive = true;
    }

    const updateData = {
      'Final_Interview_Status': status,
      'Final_Interview_Remarks': payload.remarks,
      'Final_Interview_Score': payload.score
    };
    if (isInactive) updateData['Screening_Status'] = 'Rejected';

    const success = updateRowByHeaderName('Candidate_Data', 'Candidate ID', payload.candidateId, updateData);
    if (!success) throw new Error("Candidate ID " + payload.candidateId + " not found in data sheet.");

    updateRowByHeaderName('LEAD_MASTER', 'Lead_ID', payload.candidateId, {
      'Current_Stage': nextStage,
      'Status': isInactive ? 'Inactive' : 'Active',
      'LastAction': `Technical Round: ${status}`,
      'Timestamp': new Date()
    });

    try {
      sendFinalFeedbackEmail(candInfo, payload);
    } catch (e) {
      Logger.log("Feedback Email failed: " + e.message);
    }
    return { success: true, message: `Candidate marked as ${status}.` };
  });
}

function sendFinalFeedbackEmail(candInfo, payload) {
  return hrSendMail_({
    to: candInfo.email,
    subject: `Technical Interview Update - ${candInfo.name} | NavaBharath`,
    htmlBody: hrFeedbackEmail_('Technical Interview', candInfo, payload,
      'Congratulations! You have cleared the Technical round. Our team will contact you shortly regarding the next steps.')
  });
}

function getDailyFinalStats(clientAuth, targetName) {
  return dailyRoundStats_(clientAuth, targetName, 'planned9', 'actual9', 'final_interview_status');
}

function getFinalInterviewCalendarEvents(clientAuth) {
  return roundCalendarEvents_(clientAuth, 'final_interview_date', 'panel_name', 'final_interview_status', ['', 'Pending'], 'Technical Panel');
}


// ============================================================================
// 7. MANAGEMENT INTERVIEW — OPTIONAL (sheet columns: CEO_...)
// ============================================================================

/** Technical Selected -> Management Interview (excluding Selected / Rejected / Skipped) */
function getCEOInterviewLeads(clientAuth, targetName) {
  return apiWrapper(clientAuth, (user) => {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Candidate_Data');
    if (!sheet) return [];

    let effectiveRole = user.role;
    if (user.role === 'Admin' && targetName && targetName !== 'All') effectiveRole = 'HR';
    const allowedReqs = getAllowedRequestNos(targetName || user.name, effectiveRole);

    const lastRow = sheet.getLastRow();
    if (lastRow < 8) return [];

    const data = sheet.getRange(7, 1, lastRow - 6, sheet.getLastColumn()).getValues();
    const headers = data[0].map(h => h.toString().trim().toLowerCase());
    const idx = {
      id: headers.indexOf('candidate id'),
      reqNo: headers.indexOf('request_no'),
      name: headers.indexOf('candidate_name'),
      techStat: headers.indexOf('final_interview_status'),
      schStat: headers.indexOf('ceo_schedule_status'),
      cDate: headers.indexOf('ceo_interview_date'),
      panel: headers.indexOf('ceo_interview_panel'),
      decStat: headers.indexOf('ceo_decision_status'),
      meetLink: headers.indexOf('ceo_interview_link'),
      pos: headers.indexOf('designation')
    };

    let result = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const currentReqNo = String(row[idx.reqNo]).trim();
      if (effectiveRole !== 'Admin' && !allowedReqs.includes(currentReqNo)) continue;

      const techVerdict = String(row[idx.techStat]).trim();
      const mgmtVerdict = String(row[idx.decStat]).trim();

      if (techVerdict === 'Selected' && !['Selected', 'Rejected', 'Skipped'].includes(mgmtVerdict)) {
        result.push({
          Lead_ID: String(row[idx.id]),
          Name: row[idx.name],
          ScheduleStatus: String(row[idx.schStat]).trim() || "Pending",
          DecisionStatus: mgmtVerdict || "Awaiting Interview",
          InterviewDate: row[idx.cDate] ? new Date(row[idx.cDate]).toLocaleString() : "Not Set",
          Panel: row[idx.panel] || "-",
          MeetLink: row[idx.meetLink] || "",
          Request_No: currentReqNo,
          Position: row[idx.pos] || "---"
        });
      }
    }
    return JSON.parse(JSON.stringify(result.reverse()));
  });
}

function scheduleCEOInterview(clientAuth, payload) {
  return apiWrapper(clientAuth, (user) => {
    const candInfo = getCandidateBasicInfo(payload.candidateId);
    const times = getScheduleTimes(payload.date, 45);
    const isOffline = (payload.mode === 'offline');
    let meetLink = "";
    let location = "";

    try {
      const res = createInterviewEvent_('Management Interview', candInfo, payload, times, isOffline);
      meetLink = res.meetLink;
      location = res.location;

      hrSendMail_({
        to: candInfo.email,
        subject: `Management Interview Invitation - ${candInfo.name} | NavaBharath`,
        htmlBody: hrInterviewInviteEmail_('Management Interview', candInfo, times, payload, isOffline, location, meetLink)
      });
    } catch (e) {
      throw new Error("Calendar/Email Error: " + e.message);
    }

    updateRowByHeaderName('Candidate_Data', 'Candidate ID', payload.candidateId, {
      'CEO_Schedule_Status_Time': new Date(),
      'CEO_Schedule_Status': 'Done',
      'CEO_Interview_Date': payload.date,
      'CEO_Interview_Panel': payload.panel,
      'CEO_Interview_Link': isOffline ? "Offline: " + location : meetLink,
      'CEO_Schedule_Remarks': payload.remarks
    });
    return { success: true, message: "Management Interview scheduled & invite sent!" };
  });
}

function submitCEODecision(clientAuth, payload) {
  return apiWrapper(clientAuth, (user) => {
    const candInfo = getCandidateBasicInfo(payload.candidateId);

    const isSelected = payload.status === 'Selected';
    // HR ki jagah ab seedha Final Decision jayega
    const nextStage = isSelected ? 'Final Decision' : (payload.status === 'Rejected' ? 'Rejected' : 'Management Interview');
    const pipelineStatus = (payload.status === 'Rejected') ? 'Inactive' : 'Active';

    const updateData = {
      'CEO_Decision_Status': payload.status,
      'CEO_Interview_Remarks': payload.remarks,
    };
    if (payload.status === 'Rejected') updateData['Screening_Status'] = 'Rejected';

    const success = updateRowByHeaderName('Candidate_Data', 'Candidate ID', payload.candidateId, updateData);
    if (!success) throw new Error("Candidate ID not found in data sheet.");

    updateRowByHeaderName('LEAD_MASTER', 'Lead_ID', payload.candidateId, {
      'Current_Stage': nextStage,
      'Status': pipelineStatus,
      'LastAction': `Management Round Decision: ${payload.status}`,
      'Timestamp': new Date()
    });

    try { sendCEOFeedbackEmail(candInfo, payload); } catch (e) { Logger.log("Email error: " + e.message); }
    return { success: true, message: `Candidate ${payload.status} successfully processed.` };
  });
}

function sendCEOFeedbackEmail(candInfo, payload) {
  return hrSendMail_({
    to: candInfo.email,
    subject: `Recruitment Update: Management Interview Round - ${candInfo.name} | NavaBharath`,
    htmlBody: hrFeedbackEmail_('Management Interview', candInfo, payload,
      'Congratulations! You have been shortlisted for the HR Interview round. Our team will share the schedule with you shortly.')
  });
}

function skipManagementInterview(clientAuth, payload) {
  return apiWrapper(clientAuth, (user) => {
    const ok = updateRowByHeaderName('Candidate_Data', 'Candidate ID', payload.candidateId, {
      'CEO_Decision_Status': 'Skipped',
      'CEO_Interview_Remarks': payload.reason ? ('Skipped: ' + payload.reason) : 'Direct Skip'
    });
    if (!ok) throw new Error('Candidate ID ' + payload.candidateId + ' not found.');

    updateRowByHeaderName('LEAD_MASTER', 'Lead_ID', payload.candidateId, {
      'Current_Stage': 'Final Decision', // HR se badalkar Final Decision kiya gaya
      'Status': 'Active',
      'LastAction': 'Management Interview skipped by ' + user.name,
      'Timestamp': new Date()
    });
    return { success: true, message: 'Management Interview skipped — candidate moved directly to Final Decision.' };
  });
}

function getDailyCEOStats(clientAuth, targetName) {
  return dailyRoundStats_(clientAuth, targetName, 'planned9', 'actual9', 'ceo_decision_status');
}

function getCEOInterviewCalendarEvents(clientAuth) {
  return roundCalendarEvents_(clientAuth, 'ceo_interview_date', 'ceo_interview_panel', 'ceo_decision_status', ['', 'Awaiting Interview'], 'Not Assigned');
}


// ============================================================================
// 8. HR INTERVIEW (Management Selected / Skipped -> HR — sheet columns: HR_...)
// ============================================================================

function getHRInterviewLeads(clientAuth, targetName) {
  return apiWrapper(clientAuth, (user) => {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Candidate_Data');
    if (!sheet) return [];

    let effectiveName = user.name;
    let effectiveRole = user.role;
    if (user.role === 'Admin' && targetName && targetName !== 'All') {
      effectiveName = targetName;
      effectiveRole = 'HR';
    }

    const allowedReqs = getAllowedRequestNos(effectiveName, effectiveRole);
    const lastRow = sheet.getLastRow();
    if (lastRow < 8) return [];

    const data = sheet.getRange(7, 1, lastRow - 6, sheet.getLastColumn()).getValues();
    const headers = data[0].map(h => h.toString().trim().toLowerCase());
    const idx = {
      id: headers.indexOf('candidate id'),
      reqNo: headers.indexOf('request_no'),
      name: headers.indexOf('candidate_name'),
      mgmtStat: headers.indexOf('ceo_decision_status'),
      schStat: headers.indexOf('hr_schedule_status'),
      hrDate: headers.indexOf('hr_interview_date'),
      panel: headers.indexOf('hr_interview_panel'),
      decStat: headers.indexOf('hr_decision_status'),
      meetLink: headers.indexOf('hr_interview_link'),
      pos: headers.indexOf('designation')
    };

    let result = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const currentReqNo = String(row[idx.reqNo]).trim();
      if (effectiveRole !== 'Admin' && !allowedReqs.includes(currentReqNo)) continue;

      const mgmt = String(row[idx.mgmtStat]).trim();
      const decStat = String(row[idx.decStat]).trim();

      if ((mgmt === 'Selected' || mgmt === 'Skipped') && !['Selected', 'Rejected'].includes(decStat)) {
        result.push({
          Lead_ID: String(row[idx.id]),
          Name: row[idx.name],
          ScheduleStatus: String(row[idx.schStat]).trim() || "Pending",
          DecisionStatus: decStat || "Awaiting Interview",
          InterviewDate: row[idx.hrDate] ? new Date(row[idx.hrDate]).toLocaleString() : "Not Set",
          Panel: row[idx.panel] || "-",
          MeetLink: row[idx.meetLink] || "",
          Request_No: currentReqNo,
          Position: row[idx.pos] || "---"
        });
      }
    }
    return JSON.parse(JSON.stringify(result.reverse()));
  });
}

function scheduleHRInterview(clientAuth, payload) {
  return apiWrapper(clientAuth, (user) => {
    const candInfo = getCandidateBasicInfo(payload.candidateId);
    const times = getScheduleTimes(payload.date, 45);
    const isOffline = (payload.mode === 'offline');
    let meetLink = "";
    let location = "";

    try {
      const res = createInterviewEvent_('HR Interview', candInfo, payload, times, isOffline);
      meetLink = res.meetLink;
      location = res.location;

      hrSendMail_({
        to: candInfo.email,
        subject: `Interview Invitation - ${candInfo.name} | NavaBharath`,
        htmlBody: hrInterviewInviteEmail_('HR Interview', candInfo, times, payload, isOffline, location, meetLink)
      });
    } catch (e) {
      throw new Error("Calendar/Email Error: " + e.message);
    }

    updateRowByHeaderName('Candidate_Data', 'Candidate ID', payload.candidateId, {
      'HR_Schedule_Status': 'Done',
      'HR_Interview_Date': payload.date,
      'HR_Interview_Panel': payload.panel,
      'HR_Interview_Link': isOffline ? location : meetLink,
      'HR_Schedule_Remarks': payload.remarks
    });
    return { success: true, message: "Interview Scheduled and invitation sent!" };
  });
}

function submitHRDecision(clientAuth, payload) {
  return apiWrapper(clientAuth, (user) => {
    const candInfo = getCandidateBasicInfo(payload.candidateId);

    const isSelected = payload.status === 'Selected';
    const nextStage = isSelected ? 'Final Decision' : (payload.status === 'Rejected' ? 'Rejected' : 'HR Interview');
    const pipelineStatus = (payload.status === 'Rejected') ? 'Inactive' : 'Active';

    const updateData = {
      'HR_Decision_Status': payload.status,
      'HR_Interview_Remarks': payload.remarks,
      'HR_Interview_Score': payload.score
    };
    if (payload.status === 'Rejected') updateData['Screening_Status'] = 'Rejected';

    const success = updateRowByHeaderName('Candidate_Data', 'Candidate ID', payload.candidateId, updateData);
    if (!success) throw new Error("Candidate ID " + payload.candidateId + " not found in data sheet.");

    updateRowByHeaderName('LEAD_MASTER', 'Lead_ID', payload.candidateId, {
      'Current_Stage': nextStage,
      'Status': pipelineStatus,
      'LastAction': `HR Round Decision: ${payload.status}`,
      'Timestamp': new Date()
    });

    try {
      sendHRFeedbackEmail(candInfo, payload);
    } catch (e) {
      Logger.log("Email failed but data saved: " + e.message);
    }
    return { success: true, message: `Candidate ${payload.status} successfully processed.` };
  });
}

function sendHRFeedbackEmail(candInfo, payload) {
  return hrSendMail_({
    to: candInfo.email,
    subject: `Recruitment Update: HR-Level Interview Round - ${candInfo.name} | NavaBharath`,
    htmlBody: hrFeedbackEmail_('HR Interview', candInfo, payload,
      'Congratulations! You have cleared all interview rounds. Our HR team will share the offer details with you shortly.')
  });
}

function getDailyHRStats(clientAuth, targetName) {
  return dailyRoundStats_(clientAuth, targetName, 'planned8', 'actual8', 'hr_decision_status');
}

function getHRInterviewCalendarEvents(clientAuth) {
  return roundCalendarEvents_(clientAuth, 'hr_interview_date', 'hr_interview_panel', 'hr_decision_status', ['', 'Awaiting Interview'], 'Not Assigned');
}


// ============================================================================
// 9. FINAL DISCUSSION & SALARY NEGOTIATION
// ============================================================================

function getFinalDecisionLeads(clientAuth, targetName) {
  return apiWrapper(clientAuth, (user) => {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Candidate_Data');
    if (!sheet) return [];

    let effectiveRole = user.role;
    if (user.role === 'Admin' && targetName && targetName !== 'All') effectiveRole = 'HR';
    const allowedReqs = getAllowedRequestNos(targetName || user.name, effectiveRole);

    const lastRow = sheet.getLastRow();
    if (lastRow < 8) return [];

    const data = sheet.getRange(7, 1, lastRow - 6, sheet.getLastColumn()).getValues();
    const headers = data[0].map(h => h.toString().trim().toLowerCase());
    const idx = {
      id: headers.indexOf('candidate id'),
      reqNo: headers.indexOf('request_no'),
      name: headers.indexOf('candidate_name'),
      mgmtStat: headers.indexOf('ceo_decision_status'),
      finStat: headers.indexOf('final_status'),
      negotiatedCTC: headers.indexOf('negotiated_ctc'),
      joiningDate: headers.indexOf('agreed_joining_date'),
      negRemarks: headers.indexOf('negotiation_remarks'),
      offerDate: headers.indexOf('offer_date'),
      pos: headers.indexOf('designation'),
      email: headers.indexOf('candidate_email')
    };

    const terminalStatuses = ['Hired', 'Joined', 'Offer Accepted', 'Rejected', 'Declined', 'Revoked / Cancelled'];
    const asDate = v => (v instanceof Date) ? v.toISOString().split('T')[0] : (v || "");

    let result = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (effectiveRole !== 'Admin' && !allowedReqs.includes(String(row[idx.reqNo]))) continue;

      const mgmtVerdict = String(row[idx.mgmtStat]).trim();
      const currentDecisionStatus = String(row[idx.finStat]).trim();

      // FLOW: Management Selected or Skipped -> Direct to Final Decision (Bypassing HR)
      if ((mgmtVerdict === 'Selected' || mgmtVerdict === 'Skipped') && !terminalStatuses.includes(currentDecisionStatus)) {
        result.push({
          Lead_ID: String(row[idx.id]),
          Name: row[idx.name],
          Position: row[idx.pos] || "-",
          Email: row[idx.email],
          FinalStatus: currentDecisionStatus || "Pending",
          OfferCTC: row[idx.negotiatedCTC] || "",
          FinalCTC: row[idx.negotiatedCTC] || "",
          OfferDate: asDate(row[idx.offerDate]),
          JoiningDate: asDate(row[idx.joiningDate]),
          Remarks: row[idx.negRemarks] || "",
          Request_No: String(row[idx.reqNo])
        });
      }
    }
    return JSON.parse(JSON.stringify(result.reverse()));
  });
}

/**
 * FINAL DISCUSSION & SALARY NEGOTIATION (MOM)
 *  NEGOTIATE -> Final CTC + Expected Joining Date  (Final_Status = 'Negotiated')
 *  STATUS    -> Offered / On Hold / Declined / Revoked / Cancelled / Joined
 *               (offer letter is sent separately by HR — no auto-generation)
 *  Joined    -> moves to Onboarding
 */
function submitFinalDecisionResult(clientAuth, payload) {
  return apiWrapper(clientAuth, (user) => {
    const now = new Date();
    const updateData = { 'Actual10': now };
    let stage = 'Final Discussion';
    let leadStatus = 'Active';
    let label = '';

    if (payload.mode === 'NEGOTIATE') {
      if (!payload.ctc || !payload.joiningDate) throw new Error('Final CTC and Expected Joining Date are required.');
      updateData['Final_Status'] = 'Negotiated';
      updateData['Negotiated_CTC'] = payload.ctc;
      updateData['Agreed_Joining_Date'] = payload.joiningDate;   // shown as "Expected Joining Date"
      updateData['Negotiation_Remarks'] = payload.remarks || '';
      label = 'Negotiated';
    }
    else if (payload.mode === 'STATUS') {
      const allowed = ['Offered', 'On Hold', 'Declined', 'Revoked / Cancelled', 'Joined'];
      if (allowed.indexOf(payload.status) === -1) throw new Error('Please select a valid offer status.');

      updateData['Final_Status'] = payload.status;
      updateData['Final_Decision_Remarks'] = payload.remarks || '';
      if (payload.status === 'Offered') updateData['Offer_Date'] = now;
      if (payload.status === 'Joined') {
        updateData['Joining_Date'] = payload.joinedOn || now;
        stage = 'Onboarding';
      }
      if (payload.status === 'Declined' || payload.status === 'Revoked / Cancelled') {
        updateData['Screening_Status'] = 'Rejected';
        stage = 'Closed';
        leadStatus = 'Inactive';
      }
      label = payload.status;
    }
    else {
      throw new Error('Unknown action.');
    }

    const success = updateRowByHeaderName('Candidate_Data', 'Candidate ID', payload.candidateId, updateData);
    if (!success) throw new Error("Failed to update main tracking sheet. Verify Candidate ID exists.");

    updateRowByHeaderName('LEAD_MASTER', 'Lead_ID', payload.candidateId, {
      'Current_Stage': stage,
      'Status': leadStatus,
      'LastAction': 'Final Discussion: ' + label,
      'Timestamp': now
    });

    return {
      success: true,
      message: (payload.candidateName || 'Candidate') + ' — ' + label +
        (label === 'Joined' ? '. Moved to Onboarding.' : '.')
    };
  });
}

function getDailyDecisionStats(clientAuth, targetName) {
  return apiWrapper(clientAuth, (user) => {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Candidate_Data');
    if (!sheet) return { planned: 0, processed: 0, hired: 0 };

    let effectiveRole = user.role;
    if (user.role === 'Admin' && targetName && targetName !== 'All') effectiveRole = 'HR';
    const allowedReqs = getAllowedRequestNos(targetName || user.name, effectiveRole);

    const lastRow = sheet.getLastRow();
    if (lastRow < 8) return { planned: 0, processed: 0, hired: 0 };

    const data = sheet.getRange(7, 1, lastRow - 6, sheet.getLastColumn()).getValues();
    const headers = data[0].map(h => h.toString().toLowerCase().trim());
    const idx = {
      reqNo: headers.indexOf('request_no'),
      p10: headers.indexOf('planned10'),
      a10: headers.indexOf('actual10'),
      status: headers.indexOf('final_status')
    };

    const todayStr = new Date().toDateString();
    let stats = { planned: 0, processed: 0, hired: 0 };

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (effectiveRole !== 'Admin' && !allowedReqs.includes(String(row[idx.reqNo]))) continue;

      const pDate = row[idx.p10];
      const aDate = row[idx.a10];
      if (pDate instanceof Date && pDate.toDateString() === todayStr) stats.planned++;
      if (aDate instanceof Date && aDate.toDateString() === todayStr) {
        stats.processed++;
        if (['Hired', 'Joined', 'Offer Accepted'].includes(row[idx.status])) stats.hired++;
      }
    }
    return stats;
  });
}

// ============================================================================
// 10. ONBOARDING (MOM): Checklist → Document Collection → Asset Handover → Joining Form
// ============================================================================

/* ---------- Lists (edit here — order = display order) ---------- */
const ONB_CHECKLIST = [
  'Offer acceptance received',
  'Appointment letter issued',
  'HR induction completed',
  'Safety induction completed',
  'Machine / department training assigned',
  'PPE issued (shoes, gloves, ear plugs)',
  'Medical fitness completed',
  'Added to payroll & attendance',
  'Buddy assigned'
];

const ONB_DOCUMENTS = [
  { name: 'Aadhaar Card',                    required: true  },
  { name: 'PAN Card',                        required: true  },
  { name: 'Passport Size Photo',             required: true  },
  { name: 'Educational Certificates',        required: true  },
  { name: 'Bank Details / Cancelled Cheque', required: true  },
  { name: 'Experience / Relieving Letter',   required: false },
  { name: 'Last 3 Months Salary Slips',      required: false },
  { name: 'Medical Fitness Certificate',     required: false }
];

const ONB_ASSETS = ['ID Card', 'Mobile Phone', 'SIM Card', 'Laptop / Desktop', 'Uniform & Safety Shoes', 'Locker Key'];

/** Joining Form fields (k = key, l = label/sheet column, r = required, t = type, o = options) */
const ONB_JOIN_FIELDS = [
  { k: 'full_name',     l: 'Full Name (as per Aadhaar)',  r: true },
  { k: 'father_name',   l: "Father's / Spouse Name",      r: true },
  { k: 'dob',           l: 'Date of Birth',               r: true,  t: 'date' },
  { k: 'gender',        l: 'Gender',                      r: true,  t: 'select', o: ['Male', 'Female', 'Other'] },
  { k: 'marital',       l: 'Marital Status',              r: false, t: 'select', o: ['Single', 'Married', 'Other'] },
  { k: 'blood',         l: 'Blood Group',                 r: false, t: 'select', o: ['A+', 'A-', 'B+', 'B-', 'O+', 'O-', 'AB+', 'AB-'] },
  { k: 'mobile',        l: 'Mobile Number',               r: true,  t: 'tel' },
  { k: 'alt_mobile',    l: 'Alternate Mobile Number',     r: false, t: 'tel' },
  { k: 'email',         l: 'Personal Email',              r: true,  t: 'email' },
  { k: 'current_addr',  l: 'Current Address',             r: true,  t: 'textarea' },
  { k: 'perm_addr',     l: 'Permanent Address',           r: true,  t: 'textarea' },
  { k: 'emg_name',      l: 'Emergency Contact Name',      r: true },
  { k: 'emg_relation',  l: 'Emergency Contact Relation',  r: true },
  { k: 'emg_phone',     l: 'Emergency Contact Number',    r: true,  t: 'tel' },
  { k: 'aadhaar_no',    l: 'Aadhaar Number',              r: true },
  { k: 'pan_no',        l: 'PAN Number',                  r: true },
  { k: 'uan_no',        l: 'UAN Number (if any)',         r: false },
  { k: 'bank_name',     l: 'Bank Name',                   r: true },
  { k: 'account_no',    l: 'Bank Account Number',         r: true },
  { k: 'ifsc',          l: 'IFSC Code',                   r: true },
  { k: 'qualification', l: 'Highest Qualification',       r: true },
  { k: 'prev_employer', l: 'Previous Employer (if any)',  r: false }
];

/** Drive folder for onboarding documents (blank = Resume folder). One sub-folder per candidate. */
const ONB_FOLDER_ID = '';

/** Onboarding sheets (auto-created with headers on first use) */
const ONB_SHEETS = {
  status:    { name: 'Onboarding_Status',    headers: ['Candidate ID', 'Candidate Name', 'Request_No', 'Access_Key', 'Docs_Submitted_On', 'Joining_Form_Submitted_On', 'Created_On'] },
  checklist: { name: 'Onboarding_Checklist', headers: ['Candidate ID', 'Item', 'Done', 'Done_On', 'Done_By'] },
  docs:      { name: 'Onboarding_Documents', headers: ['Candidate ID', 'Document', 'File_Link', 'Uploaded_On', 'Uploaded_By'] },
  assets:    { name: 'Asset_Register',       headers: ['Candidate ID', 'Asset', 'Details / Serial No.', 'Status', 'Issued_On', 'Issued_By', 'Remarks'] },
  joining:   { name: 'Joining_Form',         headers: ['Candidate ID', 'Submitted_On'] }
};

/* ---------- Sheet helpers ---------- */
function onbSheet_(key) {
  const def = ONB_SHEETS[key];
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(def.name);
  if (!sh) {
    sh = ss.insertSheet(def.name);
    const headers = key === 'joining' ? def.headers.concat(ONB_JOIN_FIELDS.map(f => f.l)) : def.headers;
    sh.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#2D5C00').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function onbTable_(key) {
  const sh = onbSheet_(key);
  const v = sh.getDataRange().getValues();
  return { sh: sh, headers: v[0].map(h => String(h).trim()), rows: v.slice(1) };
}

/** Update the row matching matchCols, or append a new one. Missing headers are added at the end. */
function onbUpsert_(key, matchCols, record) {
  const t = onbTable_(key);
  const full = Object.assign({}, matchCols, record);

  Object.keys(full).forEach(h => {
    if (t.headers.indexOf(h) === -1) {
      t.sh.getRange(1, t.headers.length + 1).setValue(h)
        .setFontWeight('bold').setBackground('#2D5C00').setFontColor('#ffffff');
      t.headers.push(h);
    }
  });

  let rowIdx = -1;
  for (let i = 0; i < t.rows.length; i++) {
    const ok = Object.keys(matchCols).every(h => String(t.rows[i][t.headers.indexOf(h)]).trim() === String(matchCols[h]).trim());
    if (ok) { rowIdx = i; break; }
  }

  if (rowIdx === -1) {
    t.sh.appendRow(t.headers.map(h => (full[h] !== undefined ? full[h] : '')));
  } else {
    Object.keys(record).forEach(h => t.sh.getRange(rowIdx + 2, t.headers.indexOf(h) + 1).setValue(record[h]));
  }
}

/** All rows of an onboarding sheet as objects, grouped by Candidate ID */
function onbGroup_(key) {
  const t = onbTable_(key);
  const out = {};
  t.rows.forEach(r => {
    const o = {};
    t.headers.forEach((h, i) => { o[h] = r[i]; });
    const cid = String(o['Candidate ID'] || '').trim();
    if (!cid) return;
    (out[cid] = out[cid] || []).push(o);
  });
  return out;
}

function onbFmt_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'dd MMM yyyy, hh:mm a');
  return v == null ? '' : String(v);
}

/* ---------- Access key + public links ---------- */
function onbStatusRow_(cid) {
  const g = onbGroup_('status')[cid];
  return g ? g[0] : null;
}

function onbEnsureKey_(cid, name, reqNo) {
  const row = onbStatusRow_(cid);
  if (row && row['Access_Key']) return String(row['Access_Key']);
  const key = Utilities.getUuid().replace(/-/g, '').slice(0, 20);
  onbUpsert_('status', { 'Candidate ID': cid }, {
    'Candidate Name': name || '', 'Request_No': reqNo || '', 'Access_Key': key, 'Created_On': new Date()
  });
  return key;
}

function onbLinks_(cid, key) {
  const base = String(ScriptApp.getService().getUrl() || '').replace(/\/a\/macros\/[^/]+\//, '/macros/');
  const q = '&cid=' + encodeURIComponent(cid) + '&k=' + encodeURIComponent(key);
  return { docs: base + '?onb=docs' + q, joining: base + '?onb=join' + q };
}

/** Public pages: returns the status row if Candidate ID + key match, else throws */
function onbVerify_(cid, key) {
  const row = onbStatusRow_(String(cid || '').trim());
  if (!row || !key || String(row['Access_Key']) !== String(key)) throw new Error('This link is invalid or has expired. Please contact HR.');
  return row;
}

/* ---------- Drive ---------- */
function onbCandidateFolder_(cid, name) {
  const parent = DriveApp.getFolderById(ONB_FOLDER_ID || RESUME_FOLDER_ID);
  const fname = cid + ' - ' + (name || '') + ' (Onboarding)';
  const it = parent.getFoldersByName(fname);
  return it.hasNext() ? it.next() : parent.createFolder(fname);
}

function onbSaveFile_(cid, name, docName, f) {
  const blob = Utilities.newBlob(Utilities.base64Decode(f.data), f.mimeType || 'application/octet-stream', docName + ' - ' + (f.name || 'file'));
  const file = onbCandidateFolder_(cid, name).createFile(blob);
  // Personal documents: share within the organisation only (falls back to private)
  try { file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { /* stays private */ }
  return file.getUrl();
}

/* ---------- HR side ---------- */

/** Onboarding list: candidates marked Joined (also old Hired / Offer Accepted) + progress per stage */
/** Onboarding list: candidates marked Joined (with Smart Joining Date fetch) **/
function getOnboardingLeads(clientAuth, targetName) {
  return apiWrapper(clientAuth, (user) => {
    let effectiveName = user.name;
    let effectiveRole = user.role;
    if (user.role === 'Admin' && targetName && targetName !== 'All') {
      effectiveName = targetName;
      effectiveRole = 'HR';
    }

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Candidate_Data');
    if (!sheet || sheet.getLastRow() < 8) return [];
    const allowedReqs = getAllowedRequestNos(effectiveName, effectiveRole);

    const data = sheet.getRange(7, 1, sheet.getLastRow() - 6, sheet.getLastColumn()).getValues();
    
    // Normalize headers (removes spaces, underscores for 100% accurate matching)
    const cleanHeaders = data[0].map(x => String(x).trim().toLowerCase().replace(/[^a-z0-9]/g, ''));
    const col = (name) => cleanHeaders.indexOf(name.toLowerCase().replace(/[^a-z0-9]/g, ''));

    const c = {
      id:         col('candidate id'), 
      req:        col('request_no'), 
      name:       col('candidate_name'),
      email:      col('candidate_email'), 
      pos:        col('designation'), 
      dept:       col('department'),
      fin:        col('final_status'), 
      join:       col('joining_date'),          // Primary column
      agreedJoin: col('agreed_joining_date')    // Negotiated date fallback
    };

    const checklist = onbGroup_('checklist');
    const docs = onbGroup_('docs');
    const assets = onbGroup_('assets');
    const status = onbGroup_('status');
    const requiredDocs = ONB_DOCUMENTS.filter(d => d.required).map(d => d.name);

    const out = [];
    for (let i = 1; i < data.length; i++) {
      const r = data[i];
      const reqNo = String(r[c.req] || '').trim();
      if (effectiveRole !== 'Admin' && !allowedReqs.includes(reqNo)) continue;
      if (['Joined', 'Hired', 'Offer Accepted'].indexOf(String(r[c.fin] || '').trim()) === -1) continue;

      const cid = String(r[c.id] || '').trim();
      const ck = (checklist[cid] || []).filter(x => String(x['Done']) === 'Yes' && ONB_CHECKLIST.indexOf(String(x['Item'])) > -1).length;
      const docNames = (docs[cid] || []).filter(x => x['File_Link']).map(x => String(x['Document']));
      const reqDone = requiredDocs.filter(d => docNames.indexOf(d) > -1).length;
      const issued = (assets[cid] || []).filter(x => String(x['Status']) === 'Issued').length;
      const st = (status[cid] || [])[0] || {};
      const formDone = !!st['Joining_Form_Submitted_On'];

      const pct = Math.round((
        (ONB_CHECKLIST.length ? ck / ONB_CHECKLIST.length : 1) +
        (requiredDocs.length ? reqDone / requiredDocs.length : 1) +
        (issued > 0 ? 1 : 0) +
        (formDone ? 1 : 0)
      ) / 4 * 100);

      // 👉 SMART DATE LOGIC: Check joining_date first, if empty, check agreed_joining_date
      let jd = (c.join > -1 ? r[c.join] : '') || (c.agreedJoin > -1 ? r[c.agreedJoin] : '');
      let formattedDate = '';
      
      if (jd instanceof Date) {
        formattedDate = Utilities.formatDate(jd, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      } else if (jd) {
        formattedDate = String(jd).trim();
      }

      out.push({
        Lead_ID: cid,
        Name: r[c.name],
        Email: r[c.email],
        Request_No: reqNo,
        Position: r[c.pos] || '',
        Department: r[c.dept] || '',
        JoiningDate: formattedDate,
        Summary: {
          checklistDone: ck, checklistTotal: ONB_CHECKLIST.length,
          docsUploaded: docNames.length, docsRequiredDone: reqDone, docsRequiredTotal: requiredDocs.length,
          assetsIssued: issued, joiningForm: formDone
        },
        Progress: pct
      });
    }
    return out.reverse();
  });
}

/** Full onboarding detail for one candidate (Hub) */
function getOnboardingDetail(clientAuth, candidateId) {
  return apiWrapper(clientAuth, (user) => {
    const cid = String(candidateId || '').trim();
    const info = getCandidateBasicInfo(cid);
    const key = onbEnsureKey_(cid, info.name, info.requestNo);
    const links = onbLinks_(cid, key);

    const ck = onbGroup_('checklist')[cid] || [];
    const dc = onbGroup_('docs')[cid] || [];
    const as = onbGroup_('assets')[cid] || [];
    const jf = (onbGroup_('joining')[cid] || [])[0] || null;
    const st = onbStatusRow_(cid) || {};

    return {
      id: cid,
      name: info.name,
      email: info.email,
      requestNo: info.requestNo,
      designation: info.designation,
      links: links,
      checklist: ONB_CHECKLIST.map(item => {
        const r = ck.find(x => String(x['Item']) === item) || {};
        return { item: item, done: String(r['Done']) === 'Yes', doneOn: onbFmt_(r['Done_On']), doneBy: r['Done_By'] || '' };
      }),
      documents: ONB_DOCUMENTS.map(d => {
        const r = dc.find(x => String(x['Document']) === d.name) || {};
        return { name: d.name, required: d.required, link: r['File_Link'] || '', uploadedOn: onbFmt_(r['Uploaded_On']), uploadedBy: r['Uploaded_By'] || '' };
      }),
      assets: ONB_ASSETS.map(a => {
        const r = as.find(x => String(x['Asset']) === a) || {};
        return { asset: a, status: r['Status'] || 'Not Issued', details: r['Details / Serial No.'] || '', issuedOn: onbFmt_(r['Issued_On']), issuedBy: r['Issued_By'] || '', remarks: r['Remarks'] || '' };
      }),
      docsSubmittedOn: onbFmt_(st['Docs_Submitted_On']),
      joining: {
        submittedOn: jf ? onbFmt_(jf['Submitted_On']) : '',
        fields: jf ? ONB_JOIN_FIELDS.map(f => ({ label: f.l, value: onbFmt_(jf[f.l]) })) : []
      }
    };
  });
}

/** Checklist toggle */
function saveOnboardingChecklist(clientAuth, payload) {
  return apiWrapper(clientAuth, (user) => {
    if (ONB_CHECKLIST.indexOf(payload.item) === -1) throw new Error('Unknown checklist item.');
    onbUpsert_('checklist', { 'Candidate ID': payload.candidateId, 'Item': payload.item }, {
      'Done': payload.done ? 'Yes' : 'No',
      'Done_On': payload.done ? new Date() : '',
      'Done_By': payload.done ? user.name : ''
    });
    return { success: true };
  });
}

/** Asset handover: Not Issued / Issued / Returned */
function saveOnboardingAsset(clientAuth, payload) {
  return apiWrapper(clientAuth, (user) => {
    if (ONB_ASSETS.indexOf(payload.asset) === -1) throw new Error('Unknown asset.');
    const status = ['Not Issued', 'Issued', 'Returned'].indexOf(payload.status) > -1 ? payload.status : 'Not Issued';

    const existing = (onbGroup_('assets')[payload.candidateId] || []).find(x => String(x['Asset']) === payload.asset) || {};
    const record = {
      'Details / Serial No.': payload.details || '',
      'Status': status,
      'Remarks': payload.remarks || ''
    };
    if (status === 'Issued' && !existing['Issued_On']) {
      record['Issued_On'] = new Date();
      record['Issued_By'] = user.name;
    }
    onbUpsert_('assets', { 'Candidate ID': payload.candidateId, 'Asset': payload.asset }, record);
    return { success: true, message: payload.asset + ' — ' + status };
  });
}

/** HR uploads a document on the candidate's behalf */
function uploadOnboardingDocumentHR(clientAuth, payload) {
  return apiWrapper(clientAuth, (user) => {
    if (!ONB_DOCUMENTS.some(d => d.name === payload.document)) throw new Error('Unknown document.');
    const info = getCandidateBasicInfo(payload.candidateId);
    const url = onbSaveFile_(payload.candidateId, info.name, payload.document, payload.file);
    onbUpsert_('docs', { 'Candidate ID': payload.candidateId, 'Document': payload.document }, {
      'File_Link': url, 'Uploaded_On': new Date(), 'Uploaded_By': 'HR: ' + user.name
    });
    return { success: true, message: payload.document + ' uploaded.' };
  });
}

/** Email the document-upload and/or joining-form link to the candidate (mode: docs | join | both) */
// HELPER: Check if Docs & Assets are ready for Joining Form
function onbCheckPrerequisites_(cid) {
  const docs = onbGroup_('docs')[String(cid).trim()] || [];
  const uploadedDocs = docs.filter(x => x['File_Link']).map(x => String(x['Document']));
  const requiredDocs = ONB_DOCUMENTS.filter(d => d.required).map(d => d.name);
  const docsComplete = requiredDocs.every(d => uploadedDocs.indexOf(d) > -1);

  const assets = onbGroup_('assets')[String(cid).trim()] || [];
  const assetsIssued = assets.filter(x => String(x['Status']) === 'Issued').length > 0;

  return {
    unlocked: docsComplete && assetsIssued,
    docsComplete: docsComplete,
    assetsIssued: assetsIssued
  };
}

/** Email Link: Smart detection based on stage **/
function sendOnboardingLinkEmail(clientAuth, payload) {
  return apiWrapper(clientAuth, (user) => {
    const info = getCandidateBasicInfo(payload.candidateId);
    if (!info.email) throw new Error('Candidate email not found.');
    const links = onbLinks_(payload.candidateId, onbEnsureKey_(payload.candidateId, info.name, info.requestNo));
    
    // Check prerequisites
    const prereq = onbCheckPrerequisites_(payload.candidateId);
    let mode = payload.mode || 'auto';

    // If candidate hasn't finished docs/assets, DO NOT send joining form
    if (mode === 'auto' || mode === 'both') {
      mode = prereq.unlocked ? 'join' : 'docs';
    } else if (mode === 'join' && !prereq.unlocked) {
      throw new Error('Cannot send Joining Form link yet! Candidate must upload required documents and assets must be issued first.');
    }

    const docList = ONB_DOCUMENTS.map(d => d.name + (d.required ? '' : ' (if applicable)')).join(', ');
    let content =
      '<p style="margin:0 0 10px;">Hello <b>' + hrEsc_(info.name) + '</b>,</p>' +
      '<p style="margin:0 0 14px;">Welcome to NavaBharath! Please complete your onboarding formalities as outlined below:</p>';

    if (mode === 'docs') {
      content += '<div style="margin:0 0 16px;padding:16px;background:#f8faff;border:1px solid #eef1f8;border-radius:10px;">' +
        '<p style="margin:0 0 8px;font-weight:800;color:#2D5C00;font-size:15px;">Step 1: Upload Required Documents</p>' +
        '<p style="margin:0 0 12px;font-size:12.5px;color:#5a6178;">Please upload clear copies of the following documents: ' + hrEsc_(docList) + '</p>' +
        hrButton_('Upload Documents', links.docs) + '</div>' +
        '<p style="font-size:12px;color:#8992ac;">Note: Your final Joining Form will be unlocked after document verification and asset handover.</p>';
    } 
    else if (mode === 'join') {
      content += '<div style="margin:0 0 16px;padding:16px;background:#f8faff;border:1px solid #eef1f8;border-radius:10px;">' +
        '<p style="margin:0 0 8px;font-weight:800;color:#4E9A2A;font-size:15px;">Final Step: Fill Your Official Joining Form</p>' +
        '<p style="margin:0 0 12px;font-size:12.5px;color:#5a6178;">Your documents and asset details have been processed. Please provide your personal, emergency, and bank details to complete your onboarding.</p>' +
        hrButton_('Open Joining Form', links.joining) + '</div>';
    }
    content += hrSignature_();

    hrSendMail_({
      to: info.email,
      subject: (mode === 'join' ? 'Complete Your Joining Form' : 'Document Submission') + ' - ' + info.name + ' | NavaBharath',
      htmlBody: hrWrapEmail_('Onboarding Process', content)
    });
    return { success: true, message: (mode === 'join' ? 'Joining Form link' : 'Document upload link') + ' sent to ' + info.email };
  });
}

/* ---------- Candidate side (public links — no login, verified by key) ---------- */

function getPublicOnboardingContext(cid, key, mode) {
  try {
    const row = onbVerify_(cid, key);
    
    // STRICT LOCK: Block candidate from opening the form directly if prerequisites are not met
    if (mode === 'join') {
      const prereq = onbCheckPrerequisites_(cid);
      if (!prereq.unlocked) {
        let reason = !prereq.docsComplete ? 'Please upload all required documents first.' : 'Company assets are pending issuance by HR.';
        return {
          success: false,
          locked: true,
          message: 'Joining Form is Locked: ' + reason
        };
      }
    }

    const uploaded = (onbGroup_('docs')[String(cid).trim()] || []).filter(x => x['File_Link']).map(x => String(x['Document']));
    return {
      success: true,
      data: {
        name: row['Candidate Name'] || '',
        mode: mode,
        documents: ONB_DOCUMENTS.map(d => ({ name: d.name, required: d.required, uploaded: uploaded.indexOf(d.name) > -1 })),
        fields: ONB_JOIN_FIELDS,
        joiningSubmittedOn: onbFmt_(row['Joining_Form_Submitted_On'])
      }
    };
  } catch (e) {
    return { success: false, message: e.message };
  }
}


/** One document per call (keeps each upload small) */
function submitOnboardingDocument(cid, key, docName, file) {
  try {
    const row = onbVerify_(cid, key);
    if (!ONB_DOCUMENTS.some(d => d.name === docName)) throw new Error('Unknown document.');
    if (!file || !file.data) throw new Error('No file received.');

    const url = onbSaveFile_(String(cid).trim(), row['Candidate Name'], docName, file);
    onbUpsert_('docs', { 'Candidate ID': String(cid).trim(), 'Document': docName }, {
      'File_Link': url, 'Uploaded_On': new Date(), 'Uploaded_By': 'Candidate'
    });
    onbUpsert_('status', { 'Candidate ID': String(cid).trim() }, { 'Docs_Submitted_On': new Date() });
    return { success: true };
  } catch (e) {
    return { success: false, message: e.message };
  }
}
function submitJoiningForm(cid, key, values) {
  try {
    onbVerify_(cid, key);

    // SECURITY CHECK: Do not allow submission if locked
    const prereq = onbCheckPrerequisites_(cid);
    if (!prereq.unlocked) {
      throw new Error('Submission blocked: You cannot submit this form until required documents are uploaded and assets are allocated.');
    }

    const v = values || {};
    const missing = ONB_JOIN_FIELDS.filter(f => f.r && !String(v[f.k] || '').trim()).map(f => f.l);
    if (missing.length) throw new Error('Please fill: ' + missing.join(', '));

    const record = { 'Submitted_On': new Date() };
    ONB_JOIN_FIELDS.forEach(f => { record[f.l] = String(v[f.k] || '').trim(); });

    onbUpsert_('joining', { 'Candidate ID': String(cid).trim() }, record);
    onbUpsert_('status', { 'Candidate ID': String(cid).trim() }, { 'Joining_Form_Submitted_On': new Date() });
    return { success: true };
  } catch (e) {
    return { success: false, message: e.message };
  }
}



// ============================================================================
// 11. SHARED HELPERS (sheet access, scheduling, interview rounds)
// ============================================================================

/**
 * FAST row update: finds the header row in the top 20 rows, reads only the search column,
 * then writes the given fields.
 */
function updateRowByHeaderName(sheetName, searchColName, searchValue, updateObject) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) return false;

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow === 0 || lastCol === 0) return false;

  // 1. Header row — top 20 rows only
  const topRows = sheet.getRange(1, 1, Math.min(20, lastRow), lastCol).getValues();
  const target = searchColName.toLowerCase().trim();
  let headerRowIndex = -1;
  for (let r = 0; r < topRows.length; r++) {
    if (topRows[r].map(h => String(h).toLowerCase().trim()).includes(target)) {
      headerRowIndex = r;
      break;
    }
  }
  if (headerRowIndex === -1) return false;

  const headers = topRows[headerRowIndex].map(h => h.toString().trim());
  const searchColIdx = headers.indexOf(searchColName);
  if (searchColIdx === -1) return false;

  // 2. Search column only
  const firstDataRow = headerRowIndex + 2;
  const numRows = lastRow - firstDataRow + 1;
  if (numRows < 1) return false;
  const colVals = sheet.getRange(firstDataRow, searchColIdx + 1, numRows, 1).getValues();
  const want = String(searchValue).trim();

  // 3. Write fields
  for (let i = 0; i < colVals.length; i++) {
    if (String(colVals[i][0]).trim() === want) {
      const rowNum = firstDataRow + i;
      for (let headerName in updateObject) {
        const targetColIdx = headers.indexOf(headerName);
        if (targetColIdx > -1) {
          sheet.getRange(rowNum, targetColIdx + 1).setValue(updateObject[headerName]);
        }
      }
      return true;
    }
  }
  return false;
}

/** FAST: header row + Candidate ID column, then only the matching row */
function getCandidateBasicInfo(leadId) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Candidate_Data');
  const headerRow = 7;
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();

  const headers = sheet.getRange(headerRow, 1, 1, lastCol).getValues()[0]
    .map(h => h.toString().trim().toLowerCase());
  const idColIdx = headers.indexOf('candidate id');

  if (lastRow <= headerRow || idColIdx === -1) {
    throw new Error("Candidate ID " + leadId + " not found in main data sheet.");
  }

  const ids = sheet.getRange(headerRow + 1, idColIdx + 1, lastRow - headerRow, 1).getValues();
  let rowIdx = -1;
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === String(leadId).trim()) { rowIdx = i; break; }
  }
  if (rowIdx === -1) throw new Error("Candidate ID " + leadId + " not found in main data sheet.");

  const row = sheet.getRange(headerRow + 1 + rowIdx, 1, 1, lastCol).getValues()[0];
  return {
    requestNo:   row[headers.indexOf('request_no')],
    name:        row[headers.indexOf('candidate_name')],
    email:       row[headers.indexOf('candidate_email')],
    phone:       row[headers.indexOf('candidate_contact')],
    source:      row[headers.indexOf('source')],
    designation: row[headers.indexOf('designation')]
  };
}

/** Timezone-neutral start / end / display strings for a datetime-local value */
function getScheduleTimes(dateStr, durationMinutes) {
  const parts = dateStr.split('T');
  const dateParts = parts[0].split('-');
  const timeParts = parts[1].split(':');

  const localStart = new Date(Date.UTC(
    parseInt(dateParts[0], 10), parseInt(dateParts[1], 10) - 1, parseInt(dateParts[2], 10),
    parseInt(timeParts[0], 10), parseInt(timeParts[1], 10)
  ));
  const localEnd = new Date(localStart.getTime() + durationMinutes * 60000);

  return {
    startISOStr: Utilities.formatDate(localStart, 'UTC', "yyyy-MM-dd'T'HH:mm:ss"),
    endISOStr: Utilities.formatDate(localEnd, 'UTC', "yyyy-MM-dd'T'HH:mm:ss"),
    formattedTimeIST: Utilities.formatDate(localStart, 'UTC', "EEE, MMM d, yyyy 'at' hh:mm a 'IST'"),
    absoluteStart: new Date(localStart.getTime() - 19800000)   // minus 5h 30m
  };
}

/**
 * Creates the Google Calendar event for an interview round.
 * Offline -> venue; Online -> manual link or auto Google Meet.
 * Returns { meetLink, location }.
 */
function createInterviewEvent_(round, candInfo, payload, times, isOffline) {
  const calId = CalendarApp.getDefaultCalendar().getId();
  const base = {
    summary: `${round}: ${candInfo.name}`,
    start: { dateTime: times.startISOStr, timeZone: "Asia/Kolkata" },
    end: { dateTime: times.endISOStr, timeZone: "Asia/Kolkata" },
    attendees: [{ email: candInfo.email }]
  };

  if (isOffline) {
    const location = payload.locationVal ? payload.locationVal.trim() : "Office Headquarters";
    base.description = `Panel: ${payload.panel}\nLocation: ${location}\nInstructions: ${payload.remarks}`;
    base.location = location;
    Calendar.Events.insert(base, calId);
    return { meetLink: "", location: location };
  }

  let meetLink = payload.locationVal ? payload.locationVal.trim() : "";
  if (!meetLink) {
    base.description = `Panel: ${payload.panel}\nInstructions: ${payload.remarks}`;
    base.conferenceData = { createRequest: { requestId: Utilities.getUuid(), conferenceSolutionKey: { type: 'hangoutsMeet' } } };
    const event = Calendar.Events.insert(base, calId, { conferenceDataVersion: 1 });
    meetLink = event.hangoutLink || "Meeting Link Generated";
  } else {
    base.description = `Panel: ${payload.panel}\nLink: ${meetLink}\nInstructions: ${payload.remarks}`;
    base.location = meetLink;
    Calendar.Events.insert(base, calId);
  }
  return { meetLink: meetLink, location: meetLink };
}

/** Shared: daily Planned / Conducted / Selected tiles for an interview round */
function dailyRoundStats_(clientAuth, targetName, plannedCol, actualCol, statusCol) {
  return apiWrapper(clientAuth, (user) => {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Candidate_Data');
    const empty = { planned: 0, conducted: 0, selected: 0 };
    if (!sheet) return empty;

    let effectiveRole = user.role;
    if (user.role === 'Admin' && targetName && targetName !== 'All') effectiveRole = 'HR';
    const allowedReqs = getAllowedRequestNos(targetName || user.name, effectiveRole);

    const lastRow = sheet.getLastRow();
    if (lastRow < 8) return empty;

    const data = sheet.getRange(7, 1, lastRow - 6, sheet.getLastColumn()).getValues();
    const headers = data[0].map(h => h.toString().toLowerCase().trim());
    const idx = {
      reqNo: headers.indexOf('request_no'),
      p: headers.indexOf(plannedCol),
      a: headers.indexOf(actualCol),
      status: headers.indexOf(statusCol)
    };

    const todayStr = new Date().toDateString();
    const stats = { planned: 0, conducted: 0, selected: 0 };

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (effectiveRole !== 'Admin' && !allowedReqs.includes(String(row[idx.reqNo]))) continue;

      const pDate = row[idx.p];
      const aDate = row[idx.a];
      if (pDate instanceof Date && pDate.toDateString() === todayStr) stats.planned++;
      if (aDate instanceof Date && aDate.toDateString() === todayStr) {
        stats.conducted++;
        if (row[idx.status] === 'Selected') stats.selected++;
      }
    }
    return stats;
  });
}

/** Shared: calendar events for an interview round (only interviews without a decision yet) */
function roundCalendarEvents_(clientAuth, dateCol, panelCol, decisionCol, openValues, panelFallback) {
  return apiWrapper(clientAuth, (user) => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const candSheet = ss.getSheetByName('Candidate_Data');
    const fmsSheet = ss.getSheetByName('FMS');
    if (!candSheet || !fmsSheet) return [];

    const allowedReqs = getAllowedRequestNos(user.name, user.role);

    // Request No -> Requested By (HR name)
    const fmsRaw = fmsSheet.getDataRange().getValues();
    let fHeaderIdx = -1;
    for (let r = 0; r < 10; r++) {
      if (fmsRaw[r].join("").toLowerCase().includes("request_no")) { fHeaderIdx = r; break; }
    }
    const hrLookupMap = {};
    if (fHeaderIdx > -1) {
      const fHeaders = fmsRaw[fHeaderIdx].map(h => h.toString().toLowerCase().trim());
      fmsRaw.slice(fHeaderIdx + 1).forEach(row => {
        const rNo = String(row[fHeaders.indexOf('request_no')]).trim();
        if (rNo) hrLookupMap[rNo] = String(row[fHeaders.indexOf('requested_by')]).trim();
      });
    }

    const lastRow = candSheet.getLastRow();
    if (lastRow < 8) return [];
    const candData = candSheet.getRange(7, 1, lastRow - 6, candSheet.getLastColumn()).getValues();
    const cHeaders = candData[0].map(h => h.toString().trim().toLowerCase());
    const idx = {
      name: cHeaders.indexOf('candidate_name'),
      reqNo: cHeaders.indexOf('request_no'),
      date: cHeaders.indexOf(dateCol),
      panel: cHeaders.indexOf(panelCol),
      decision: cHeaders.indexOf(decisionCol)
    };

    return candData.slice(1)
      .filter(row => {
        const reqNo = String(row[idx.reqNo]).trim();
        const isOwner = (user.role === 'Admin' || allowedReqs.includes(reqNo));
        return isOwner && (row[idx.date] instanceof Date) && openValues.includes(String(row[idx.decision]).trim());
      })
      .map(row => {
        const reqNo = String(row[idx.reqNo]).trim();
        return {
          candidate: row[idx.name],
          panel: row[idx.panel] || panelFallback,
          hr: hrLookupMap[reqNo] || "Unassigned",
          date: row[idx.date].toISOString()
        };
      });
  });
}


// ============================================================================
// 12. PERFORMANCE CACHES & SMALL HELPERS
// ============================================================================

/** Job-ownership cache (5 min, auto-reset on new job) */
function fmsCacheVersion_() {
  const c = CacheService.getScriptCache();
  let v = c.get('fms_ver');
  if (!v) { v = String(Date.now()); c.put('fms_ver', v, 21600); }
  return v;
}

function bumpFmsCache_() {
  CacheService.getScriptCache().put('fms_ver', String(Date.now()), 21600);
}

/** Request Nos the user owns (Requested_By). Admin = all. Cached. */
function getAllowedRequestNos(userName, userRole) {
  try {
    const c = CacheService.getScriptCache();
    const raw = String(userRole) + '|' + JSON.stringify(userName);
    const hash = Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, raw));
    const key = 'allow_' + fmsCacheVersion_() + '_' + hash;

    const hit = c.get(key);
    if (hit) return JSON.parse(hit);

    const res = getAllowedRequestNosRaw_(userName, userRole);
    const json = JSON.stringify(res);
    if (json.length < 90000) c.put(key, json, 300);
    return res;
  } catch (e) {
    return getAllowedRequestNosRaw_(userName, userRole);
  }
}

function getAllowedRequestNosRaw_(userName, userRole) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('FMS');
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();

  let hIdx = -1;
  for (let r = 0; r < 10; r++) {
    if (data[r].join("").toLowerCase().includes("request_no")) { hIdx = r; break; }
  }
  if (hIdx === -1) return [];

  const headers = data[hIdx].map(h => h.toString().toLowerCase().trim());
  const reqIdx = headers.indexOf('request_no');
  const respIdx = headers.indexOf('requested_by');
  const rows = data.slice(hIdx + 1);
  if (userRole === 'Admin') return rows.map(r => String(r[reqIdx]).trim());

  return rows
    .filter(r => {
      const respString = String(r[respIdx] || "").trim();
      if (!respString) return false;
      const namesInSheet = respString.split(',').map(n => n.trim());
      if (Array.isArray(userName)) return userName.some(name => namesInSheet.includes(name));
      return namesInSheet.includes(userName);
    })
    .map(r => String(r[reqIdx]).trim());
}

/** Candidate Application Form link per job (?req=REQxxx), public /macros/ format */
var FORM_BASE_URL_ = null;
function getCandidateFormLink_(reqNo) {
  if (!FORM_BASE_URL_) {
    FORM_BASE_URL_ = String(ScriptApp.getService().getUrl() || '').replace(/\/a\/macros\/[^/]+\//, '/macros/');
  }
  return FORM_BASE_URL_ + '?req=' + encodeURIComponent(String(reqNo || '').trim());
}

/** JD file name with the correct extension (PDF / Word / Image) */
function jdFileName_(reqId, f) {
  const map = {
    'application/pdf': 'pdf',
    'application/msword': 'doc',
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document': 'docx',
    'image/jpeg': 'jpg',
    'image/png': 'png',
    'image/webp': 'webp',
    'image/gif': 'gif'
  };
  const ext = map[f && f.mimeType] || String((f && f.name) || '').split('.').pop() || 'pdf';
  return reqId + '_JD.' + ext;
}

/** Vacancy tracker: filled positions per Request No. (Hired / Joined / Offer Accepted) */
var FILL_MEMO_ = null;
function getFilledCountsByRequest_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Candidate_Data');
  if (!sheet) return {};
  const lastRow = sheet.getLastRow();
  if (lastRow < 8) return {};

  const headers = sheet.getRange(7, 1, 1, sheet.getLastColumn()).getValues()[0]
    .map(h => String(h).trim().toLowerCase());
  const reqIdx = headers.indexOf('request_no');
  const finIdx = headers.indexOf('final_status');
  if (reqIdx === -1 || finIdx === -1) return {};

  const n = lastRow - 7;
  const reqs = sheet.getRange(8, reqIdx + 1, n, 1).getValues();
  const fins = sheet.getRange(8, finIdx + 1, n, 1).getValues();
  const FILLED = ['Hired', 'Joined', 'Offer Accepted'];

  const counts = {};
  for (let i = 0; i < n; i++) {
    const req = String(reqs[i][0] || '').trim();
    const fin = String(fins[i][0] || '').trim();
    if (req && FILLED.indexOf(fin) > -1) counts[req] = (counts[req] || 0) + 1;
  }
  return counts;
}

function filledCount_(reqNo) {
  if (!FILL_MEMO_) FILL_MEMO_ = getFilledCountsByRequest_();
  return FILL_MEMO_[String(reqNo || '').trim()] || 0;
}

/** JD Post Portal: total applications per Request No. */
var APPS_MEMO_ = null;
function applicantCount_(reqNo) {
  if (!APPS_MEMO_) {
    APPS_MEMO_ = {};
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Candidate_Data');
    if (sheet && sheet.getLastRow() >= 8) {
      const headers = sheet.getRange(7, 1, 1, sheet.getLastColumn()).getValues()[0]
        .map(h => String(h).trim().toLowerCase());
      const reqIdx = headers.indexOf('request_no');
      if (reqIdx > -1) {
        sheet.getRange(8, reqIdx + 1, sheet.getLastRow() - 7, 1).getValues().forEach(r => {
          const k = String(r[0] || '').trim();
          if (k) APPS_MEMO_[k] = (APPS_MEMO_[k] || 0) + 1;
        });
      }
    }
  }
  return APPS_MEMO_[String(reqNo || '').trim()] || 0;
}


const HR_MAIL_SENDER_NAME = 'Navabharath HR';
const HR_REPLY_TO = '';   // 👈 HR official email (empty = no reply-to)
const HR_SIGNATURE_HTML = 'HR Team<br>Navabharath Packaging';
const HR_EMAIL_LOGO_URL = 'https://5.imimg.com/data5/JY/MJ/QS/SELLER-4275406/capture-90x90.PNG';
const HR_BRAND_NAME = 'NAVABHARATH PACKAGING';
const HR_BRAND_ADDR = 'Hyderabad, Telangana';   // 👈 put the full office address here

/** All candidate mails go through this: sender name + reply-to +  template *//** 
 * Final clean version - Isse purane wale hrSendMail_ ko replace kar dein 
 * aur do baar paste na karein.
 */
function hrSendMail_(opts) {

  const mail = { htmlBody: opts.htmlBody, name: HR_MAIL_SENDER_NAME };
  if (HR_REPLY_TO) mail.replyTo = HR_REPLY_TO;
  GmailApp.sendEmail(opts.to, opts.subject, "", mail);
  return true;
}
function hrEsc_(v) {
  return String(v == null ? '' : v)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function hrWrapEmail_(title, contentHtml) {
  return `
  <div style="background:#eef1f8;padding:32px 12px;font-family:'Segoe UI',Arial,sans-serif;">
    <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:600px;margin:0 auto;background:#ffffff;border-radius:14px;overflow:hidden;">
      <tr>
        <td style="background:#2D5C00;border-bottom:4px solid #4E9A2A;padding:24px 28px;">
          <table role="presentation" cellpadding="0" cellspacing="0"><tr>
            <td style="vertical-align:middle;padding-right:14px;">
              <table role="presentation" cellpadding="0" cellspacing="0" border="0"><tr>
                <td width="52" height="52" align="center" valign="middle" bgcolor="#ffffff" style="width:52px;height:52px;background:#ffffff;border-radius:12px;">
                  <img src="${HR_EMAIL_LOGO_URL}" width="40" height="40" alt="NavaBharath" border="0" style="display:block;width:40px;height:40px;border:0;">
                </td>
              </tr></table>
            </td>
            <td style="vertical-align:middle;">
              <div style="color:#ffffff;font-size:15px;font-weight:800;letter-spacing:.4px;">${HR_BRAND_NAME}</div>
              <div style="color:rgba(255,255,255,0.8);font-size:11px;margin-top:2px;">${HR_BRAND_ADDR}</div>
            </td>
          </tr></table>
        </td>
      </tr>
      <tr><td style="padding:22px 28px 4px;">
        <div style="font-size:17px;font-weight:800;color:#2D5C00;">${hrEsc_(title)}</div>
        <div style="height:3px;width:44px;background:#4E9A2A;border-radius:3px;margin-top:8px;"></div>
      </td></tr>
      <tr><td style="padding:14px 28px 24px;color:#1b2140;font-size:14px;line-height:1.7;">${contentHtml}</td></tr>
      <tr><td style="padding:16px 28px 22px;border-top:1px solid #e6eaf3;font-size:11px;color:#8992ac;line-height:1.6;">
        This is an automated email from <b style="color:#5a6178;">NavaBharath HR</b>.${HR_REPLY_TO ? ' For any query, simply reply to this email.' : ' Please do not reply directly to this email.'}
      </td></tr>
    </table>
    <div style="text-align:center;font-size:10.5px;color:#a6adc4;margin-top:14px;">
      © ${new Date().getFullYear()} NavaBharath (India) Limited. All rights reserved.
    </div>
  </div>`;
}

function hrInfoTable_(rows) {
  const lbl = 'padding:10px 14px;background:#f8faff;border-bottom:1px solid #eef1f8;font-size:11px;font-weight:700;color:#6b7290;text-transform:uppercase;letter-spacing:.3px;white-space:nowrap;width:38%;';
  const val = 'padding:10px 14px;background:#f8faff;border-bottom:1px solid #eef1f8;font-size:13.5px;color:#1b2140;font-weight:600;';
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border:1px solid #eef1f8;border-radius:10px;overflow:hidden;margin:8px 0 18px;">' +
    rows.filter(function (r) { return r && r[1]; }).map(function (r) {
      return '<tr><td style="' + lbl + '">' + r[0] + '</td><td style="' + val + '">' + r[1] + '</td></tr>';
    }).join('') + '</table>';
}

function hrNoteBox_(label, text, color) {
  return '<div style="margin:0 0 18px;padding:12px 16px;background:#f8faff;border-left:4px solid ' + color + ';border-radius:8px;">' +
    '<div style="font-size:11px;font-weight:800;color:#6b7290;text-transform:uppercase;letter-spacing:.4px;margin-bottom:4px;">' + hrEsc_(label) + '</div>' +
    '<div style="font-size:13.5px;color:#334155;white-space:pre-line;">' + hrEsc_(text) + '</div></div>';
}

function hrButton_(label, url) {
  return '<a href="' + url + '" target="_blank" style="display:inline-block;background:#2D5C00;color:#ffffff;text-decoration:none;font-weight:700;font-size:13px;padding:10px 22px;border-radius:8px;">' + hrEsc_(label) + '</a>';
}

function hrSignature_() {
  return '<p style="margin:22px 0 0;">Regards,<br><b style="color:#2D5C00;">' + HR_SIGNATURE_HTML + '</b></p>';
}

/** Interview Invite (Technical / Management / HR) */
function hrInterviewInviteEmail_(round, candInfo, times, payload, isOffline, location, meetLink) {
  const hasLink = /^https?:\/\//i.test(String(meetLink || ''));
  const placeRow = isOffline
    ? ['Venue', hrEsc_(location)]
    : ['Meeting Link', hasLink ? hrButton_('Join Interview', meetLink) : hrEsc_(meetLink || 'Will be shared separately')];

  const content =
    '<p style="margin:0 0 10px;">Hello <b>' + hrEsc_(candInfo.name) + '</b>,</p>' +
    '<p style="margin:0 0 12px;">We are pleased to invite you for the <b>' + hrEsc_(round) + '</b> for the <b>' +
      hrEsc_(candInfo.designation || 'applied') + '</b> position at NavaBharath.</p>' +
    hrInfoTable_([
      ['Interview Round', hrEsc_(round)],
      ['Date &amp; Time', hrEsc_(times.formattedTimeIST)],
      ['Interviewer / Panel', hrEsc_(payload.panel)],
      ['Mode', isOffline ? 'Offline (In-person)' : 'Online'],
      placeRow
    ]) +
    (payload.remarks ? hrNoteBox_('Instructions', payload.remarks, '#4E9A2A') : '') +
    '<p style="margin:0;font-size:13px;color:#5a6178;">Please be available 10 minutes before the scheduled time' +
      (isOffline ? ' and carry a copy of your resume and a valid ID proof.' : ' and ensure a stable internet connection.') + '</p>' +
    hrSignature_();

  return hrWrapEmail_(round + ' Invitation', content);
}

/** Interview Result / Feedback (Technical / Management / HR) */
function hrFeedbackEmail_(round, candInfo, payload, selectedMsg) {
  const st = String(payload.status || '');
  const color = st === 'Selected' ? '#4E9A2A' : (st === 'Rejected' ? '#e74c3c' : '#f0a500');
  let msg;
  if (st === 'Selected') msg = selectedMsg;
  else if (st === 'Rejected') msg = 'We appreciate the time you invested in this process. While we will not be moving forward with your candidature at this stage, we will keep your profile for future openings that match your experience.';
  else msg = 'Your profile is currently on hold for this position. Our HR team will get back to you with an update.';

  const content =
    '<p style="margin:0 0 10px;">Hello <b>' + hrEsc_(candInfo.name) + '</b>,</p>' +
    '<p style="margin:0 0 14px;">Thank you for attending the <b>' + hrEsc_(round) + '</b>' +
      (payload.interviewDate ? ' held on <b>' + hrEsc_(payload.interviewDate) + '</b>' : '') + '.</p>' +
    '<div style="margin:0 0 18px;"><span style="display:inline-block;padding:6px 18px;border-radius:50px;border:1px solid ' + color + ';color:' + color + ';background:' + color + '1A;font-weight:800;font-size:12px;text-transform:uppercase;letter-spacing:.5px;">' + hrEsc_(st) + '</span></div>' +
    (payload.remarks ? hrNoteBox_('Interview Feedback', payload.remarks, color) : '') +
    '<p style="margin:0;' + (st === 'Selected' ? 'font-weight:700;color:#2D5C00;' : '') + '">' + hrEsc_(msg) + '</p>' +
    hrSignature_();

  return hrWrapEmail_(round + ' – Result', content);
}


function debugPipeline() {
  const auth = { user: { name: 'Pankaj Kannavedia', role: 'Admin', email: 'x' }, exp: Date.now() + 3600000 };
  const res = getPipelineCandidates(auth, 'All');
  Logger.log(JSON.stringify(res).slice(0, 1500));
}

// NEW FUNCTION FOR BULK ASSET SAVING
function saveAllOnboardingAssets(clientAuth, payload) {
  return apiWrapper(clientAuth, (user) => {
    const cid = payload.candidateId;
    const items = payload.assets; // Array of 6 assets
    
    items.forEach(item => {
        const status = ['Not Issued', 'Issued', 'Returned'].indexOf(item.status) > -1 ? item.status : 'Not Issued';
        const existing = (onbGroup_('assets')[cid] || []).find(x => String(x['Asset']) === item.asset) || {};
        
        const record = {
          'Details / Serial No.': item.details || '', // Optional
          'Status': status,
          'Remarks': item.remarks || '' // Optional
        };
        
        // Add stamp only if newly issued
        if (status === 'Issued' && !existing['Issued_On']) {
          record['Issued_On'] = new Date();
          record['Issued_By'] = user.name;
        }
        
        onbUpsert_('assets', { 'Candidate ID': cid, 'Asset': item.asset }, record);
    });
    
    return { success: true, message: 'All assets saved successfully.' };
  });
}
function authorizeGmail() {
  // GmailApp call karte hi Google aapse access maangega
  GmailApp.sendEmail(Session.getActiveUser().getEmail(), "Permission Test", "This script is authorized to send emails.");
  Logger.log("Authorization success!");
}
// Purane code ki jagah isse use karein taaki sheet baar-baar load na ho
var sheetCache = {};
function getSheet(name) {
  if (!sheetCache[name]) {
    sheetCache[name] = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  }
  return sheetCache[name];
}

/* =====================================================================
   NAVABHARATH CENTRAL HUB LOGIN
   HRMS uses the hub's users, passwords and roles (Users_Master + Permissions_Matrix).
   These two functions replace the older processLogin / verifyHubSso above (the last one in the file wins).
   ===================================================================== */
const HUB_SS_ID = '1RvytCJgsJN-8cFHESrPWsE71DwOgZoTxKFJ9KaYazV4';   // Central Hub sheet
const HUB_MODULE_ID = 'MOD-HRMS';                                    // same ID as in the hub's Modules_Master

function hubRows_(name) {
  const sh = SpreadsheetApp.openById(HUB_SS_ID).getSheetByName(name);
  if (!sh) throw new Error(name + ' sheet not found in the Central Hub spreadsheet.');
  return sh.getDataRange().getValues();
}

// One user from Users_Master, found by email or User ID (headers read by name)
function hubUserBy_(idOrEmail) {
  const key = String(idOrEmail || '').trim().toLowerCase();
  if (!key) return null;
  const v = hubRows_('Users_Master');
  const h = v[0].map(function (x) { return String(x || '').trim().toLowerCase(); });
  const c = function (keys) { for (var k = 0; k < keys.length; k++) { var i = h.indexOf(keys[k]); if (i > -1) return i; } return -1; };
  const iId = c(['user id', 'id']), iName = c(['full name', 'name']), iEmail = c(['email id', 'email', 'email address']),
        iSt = c(['status']), iPass = c(['password', 'pass', 'pwd']);
  const g = function (r, i) { return i > -1 ? String(r[i] == null ? '' : r[i]).trim() : ''; };
  for (var r = 1; r < v.length; r++) {
    const row = v[r], em = g(row, iEmail).toLowerCase(), id = g(row, iId).toLowerCase();
    if ((em && em === key) || (id && id === key)) {
      return { id: g(row, iId), name: g(row, iName) || g(row, iEmail), email: em,
               pass: g(row, iPass), active: !g(row, iSt) || /^active$/i.test(g(row, iSt)) };
    }
  }
  return null;
}

// Role of this email for HRMS in Permissions_Matrix ('' = no HRMS access). A = emails, C = modules, D = role, E = Allowed/Blocked
function hubHrmsRole_(email) {
  const em = String(email || '').trim().toLowerCase();
  const v = hubRows_('Permissions_Matrix');
  for (var i = 1; i < v.length; i++) {
    const r = v[i];
    if (String(r[4] || 'Allowed').trim().toLowerCase() !== 'allowed') continue;
    if (String(r[2] || '').split(',').map(function (s) { return s.trim(); }).indexOf(HUB_MODULE_ID) < 0) continue;
    const emails = String(r[0] || '').toLowerCase().split(',').map(function (s) { return s.trim(); });
    if (emails.indexOf(em) > -1) return String(r[3] || 'HR').trim() || 'HR';
  }
  return '';
}

// Hub role -> HRMS role. ADMIN = Admin; DOER / USER / blank = HR; anything else keeps its name (e.g. Interviewer)
function toHrmsRole_(r) {
  r = String(r || '').trim();
  if (/^(super\s*)?admin$/i.test(r)) return 'Admin';
  if (!r || /^(doer|user|member)$/i.test(r)) return 'HR';
  if (/^hr$/i.test(r)) return 'HR';
  return r.charAt(0).toUpperCase() + r.slice(1).toLowerCase();
}

function startHrmsSession_(u, role) {
  const user = { email: u.email, name: u.name || u.email, role: role };
  const expMs = Date.now() + 8 * 60 * 60 * 1000;      // 8-hour session
  return { success: true, user: user, exp: expMs, sig: hrmsSessionSig_(user, expMs) };
}

/** HRMS login screen: Central Hub email / User ID + hub password. */
function processLogin(email, password) {
  try {
    const id = String(email || '').trim().toLowerCase(), pass = String(password || '').trim();
    if (!id || !pass) return { success: false, message: 'Enter your email / User ID and password' };
    const u = hubUserBy_(id);
    if (!u || !u.pass || u.pass !== pass) return { success: false, message: 'Invalid Email or Password' };
    if (!u.active) return { success: false, message: 'Account Inactive' };
    const role = hubHrmsRole_(u.email);
    if (!role) return { success: false, message: 'You do not have HRMS access. Ask the admin to allow it in Users Directory.' };
    return startHrmsSession_(u, toHrmsRole_(role));
  } catch (e) {
    return { success: false, message: 'Server Error: ' + e.message };
  }
}

/** Opened from the Central Hub: checks the hub's signed link, then the same hub user + role. */
function verifyHubSso(p) {
  try {
    p = p || {};
    const email = String(p.loginEmail || '').trim().toLowerCase();
    if (!email) throw new Error('No hub user received.');
    const secret = PropertiesService.getScriptProperties().getProperty('SSO_SECRET');
    if (!secret) throw new Error('SSO_SECRET is not set in Script properties.');
    const linkRole = String(p.moduleRole || ''), exp = String(p.ssoExp || '');
    if (!exp || Number(exp) < Date.now()) throw new Error('Hub link expired. Open HRMS again from the Central Hub.');
    const want = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(email + '|' + linkRole + '|' + exp, secret));
    if (want !== String(p.ssoSig || '')) throw new Error('Invalid hub link. Open HRMS again from the Central Hub.');

    const u = hubUserBy_(email) || { email: email, name: String(p.loginName || email).trim(), active: true };
    if (!u.active) throw new Error('Your account is inactive.');
    const role = hubHrmsRole_(email) || linkRole;
    if (!role) throw new Error('You do not have HRMS access. Ask the admin to allow it in Users Directory.');
    return startHrmsSession_(u, toHrmsRole_(role));
  } catch (e) {
    Logger.log('Hub SSO Error: ' + e.message);
    return { success: false, message: e.message };
  }
}