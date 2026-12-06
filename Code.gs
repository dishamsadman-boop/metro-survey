/**
 * BILINGUAL MICROMOBILITY SURVEY BACKEND
 * English and Bangla versions use the SAME canonical question keys/values.
 * Both "Work/office" and "কাজ/অফিস" are saved as q3_purpose = "Work/office".
 *
 * Version 7.1
 *  - doPost(): the GitHub Pages copy of the survey saves answers by POSTing JSON here.
 *    (Fixes "Sorry, unable to open the file" on phones signed into several Google accounts.)
 * Version 7
 *  - survey_version column in both sheets (rows without it = "v6").
 *  - Q3 purpose is multi-select: saved as a " | " list plus one 0/1 column per purpose (q3_pur_*).
 *    An old single-answer string is still accepted.
 * Version 6 (shorter): importance ratings, likelihood question and environment statements removed;
 *   barrier list trimmed to 11.
 * Version 5 (latent-demand completeness)
 *  - Destination end of the trip: egress_station, egress_km, egress_mode.
 *  - phone_payment (smartphone + bKash/Nagad eligibility), sp_certainty (1-5, for bias calibration).
 *  - Attitude statements att_SAF1..att_ATT3 (SAF2 reverse-worded) + attention check (att_check_pass).
 *  - collection_source / interviewer from the link (?src=...&int=...), duration_sec.
 * Version 4 (expert review)
 *  - Consent column; Q22 income is now MONTHLY HOUSEHOLD income (column name kept: q22_income).
 *  - Q9 asks what the respondent has RIDDEN: bicycle / e-bike / motorcycle or scooter.
 *  - Three new barrier options.
 * Version 3
 *  - doGet() adds the viewport meta tag (phones).
 *  - Barrier question is multi-select: saved as a " | " list plus one 0/1 column per reason.
 *  - SP design: 3 blocks x 5 scenarios; block and design row saved for every scenario.
 *  - Vehicle photos are now embedded in index.html (no Image.gs / Drive needed).
 */



const SPREADSHEET_ID = "1hsDsIT2IMbwDyNxI5xrf5W1d6-UPpmuU2KS80884B5M";
const WIDE_SHEET = "Responses_Wide";
const LONG_SHEET = "SP_Long";

function doGet() {
  return HtmlService.createHtmlOutputFromFile("index")
    .setTitle("Shared Bicycle, E-bike & Moped (E-scooty) Survey - Dhaka Metro")
    .addMetaTag("viewport", "width=device-width, initial-scale=1, viewport-fit=cover")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* Called by the GitHub Pages copy of the survey (fetch POST, body = JSON text). */
function doPost(e) {
  let out;
  try {
    const data = JSON.parse(e.postData.contents);
    out = saveSurveyResponse(data);
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function saveSurveyResponse(data) {
  if (!data || data.consent !== true) throw new Error("Consent not given.");
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const wide = getOrCreateSheet_(ss, WIDE_SHEET);
    const long = getOrCreateSheet_(ss, LONG_SHEET);
    const serverTimestamp = new Date();

    appendObjectRow_(wide, buildWideObject_(data, serverTimestamp));
    appendLongRows_(long, data, serverTimestamp);

    return {
      ok: true,
      response_id: data.response_id,
      saved_at: serverTimestamp.toISOString()
    };
  } catch (err) {
    console.error(err);
    throw new Error("Could not save survey response: " + err.message);
  } finally {
    lock.releaseLock();
  }
}

function getOrCreateSheet_(ss, name) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

function buildWideObject_(d, serverTimestamp) {
  const o = {
    response_id: d.response_id || "",
    survey_language: d.survey_language || "",
    survey_version: d.survey_version || "v6",
    server_timestamp: serverTimestamp,
    client_submitted_at: d.client_submitted_at || "",
    consent: d.consent === true ? "Yes" : "No",
    collection_source: d.collection_source || "",
    interviewer: d.interviewer || "",
    duration_sec: d.duration_sec ?? "",

    q1_frequency: d.q1_frequency || "",
    q2_station: d.q2_station || "",
    q3_purpose: purposeList_(d).join(" | "),
    q3_purpose_other: d.q3_purpose_other || "",
    q4_current_mode: d.q4_mode || "",
    q5_distance_km: d.q5_distance_km ?? "",
    q6_travel_time_min: d.q6_time_min ?? "",
    q7_current_cost_bdt: d.q7_cost_bdt ?? "",
    q8_current_wait_min: d.q8_wait_min ?? "",

    egress_station: d.q9_exit_station || "",
    egress_km: d.q10_egress_km ?? "",
    egress_mode: d.q11_egress_mode || "",
    phone_payment: d.q13_phone_payment || "",
    sp_certainty: d.q19_sp_certainty ?? "",

    q9_bicycle_experience: d.q9_experience?.bicycle || "",
    q9_ebike_experience: d.q9_experience?.ebike || "",
    q9_moped_scooter_experience: d.q9_experience?.moped_scooter || "",

    q18_expected_uses_week: d.q18_uses_week ?? "",
    q19_barriers: Array.isArray(d.q19_barriers) ? d.q19_barriers.join(" | ") : "",
    q19_barrier_other: d.q19_barrier_other || "",

    q20_age: d.q20_age ?? "",
    q21_gender: d.q21_gender || "",
    q22_occupation: d.q22_occupation || "",
    q22_occupation_other: d.q22_occupation_other || "",
    q22_income: d.q22_income || "",
    q22_bicycle_access: d.q22_vehicle_access?.bicycle || "",
    q22_motorcycle_access: d.q22_vehicle_access?.motorcycle || "",
    q22_private_car_access: d.q22_vehicle_access?.private_car || ""
  };

  const purposes = purposeList_(d);
  PURPOSES_.forEach(function(p) {
    o["q3_pur_" + slug_(p)] = purposes.indexOf(p) > -1 ? 1 : 0;
  });

  BARRIERS_.forEach(function(b) {
    o["q19_bar_" + slug_(b)] = (Array.isArray(d.q19_barriers) && d.q19_barriers.indexOf(b) > -1) ? 1 : 0;
  });

  o.sp_block = d.sp_block ?? "";

  const A = d.q21_attitudes || {};
  ["SAF1","SAF2","SAF3","ATT1","ATT2","ATT3"].forEach(function(k) {
    o["att_" + k] = A[k] ?? "";
  });
  o.att_check_pass = A.CHECK === 2 ? 1 : 0;

  if (d.q10_importance) {
    Object.keys(d.q10_importance).forEach(function(key) {
      o["q10_imp_" + slug_(key)] = d.q10_importance[key];
    });
  }

  (d.sp_tasks || []).forEach(function(task, idx) {
    const p = "sp" + (idx + 1) + "_";
    o[p + "choice"] = task.choice || "";
    o[p + "design_row"] = task.design_row ?? "";

    o[p + "current_mode"] = task.current?.display || "";
    o[p + "current_time"] = task.current?.time ?? "";
    o[p + "current_cost"] = task.current?.cost ?? "";
    o[p + "current_wait"] = task.current?.wait ?? "";
    o[p + "current_route"] = task.current?.route || "";

    o[p + "bike_time"] = task.bicycle?.time ?? "";
    o[p + "bike_cost"] = task.bicycle?.cost ?? "";
    o[p + "bike_wait"] = task.bicycle?.wait ?? "";
    o[p + "bike_route"] = task.bicycle?.route || "";

    o[p + "ebike_time"] = task.ebike?.time ?? "";
    o[p + "ebike_cost"] = task.ebike?.cost ?? "";
    o[p + "ebike_wait"] = task.ebike?.wait ?? "";
    o[p + "ebike_route"] = task.ebike?.route || "";

    o[p + "moped_time"] = task.moped?.time ?? "";
    o[p + "moped_cost"] = task.moped?.cost ?? "";
    o[p + "moped_wait"] = task.moped?.wait ?? "";
    o[p + "moped_route"] = task.moped?.route || "";
  });

  return o;
}

function appendObjectRow_(sheet, obj) {
  const keys = Object.keys(obj);

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, keys.length).setValues([keys]);
    styleHeader_(sheet, keys.length);
  }

  let headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const missing = keys.filter(k => headers.indexOf(k) === -1);

  if (missing.length) {
    sheet.getRange(1, headers.length + 1, 1, missing.length).setValues([missing]);
    sheet.getRange(1, headers.length + 1, 1, missing.length)
      .setFontWeight("bold")
      .setBackground("#DCE6F1");
    headers = headers.concat(missing);
  }

  const row = headers.map(h =>
    Object.prototype.hasOwnProperty.call(obj, h) ? clean_(obj[h]) : ""
  );
  sheet.appendRow(row);
}

function appendLongRows_(sheet, d, serverTimestamp) {
  const headers = [
    "respondent_id","survey_language","server_timestamp","block","design_row","scenario",
    "alternative","alternative_code","chosen",
    "travel_time_min","cost_bdt","wait_time_min","route_condition",
    "current_mode","distance_km",
    "q20_age","q21_gender","q22_income",
    "sp_certainty","phone_payment","survey_version"
  ];

  ensureHeaders_(sheet, headers);
  const currentHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

  const rowsAsObjects = [];
  (d.sp_tasks || []).forEach(function(task) {
    const alternatives = [
      ["Current mode", 0, task.current],
      ["Shared bicycle", 1, task.bicycle],
      ["Shared e-bike", 2, task.ebike],
      ["Shared moped", 3, task.moped]
    ];

    alternatives.forEach(function(a) {
      rowsAsObjects.push({
        respondent_id: d.response_id || "",
        survey_language: d.survey_language || "",
        server_timestamp: serverTimestamp,
        block: task.block ?? d.sp_block ?? "",
        design_row: task.design_row ?? "",
        scenario: task.scenario,
        alternative: a[0],
        alternative_code: a[1],
        chosen: task.choice === a[0] ? 1 : 0,
        travel_time_min: a[2]?.time ?? "",
        cost_bdt: a[2]?.cost ?? "",
        wait_time_min: a[2]?.wait ?? "",
        route_condition: a[2]?.route ?? "",
        current_mode: d.q4_mode || "",
        distance_km: d.q5_distance_km ?? "",
        q20_age: d.q20_age ?? "",
        q21_gender: d.q21_gender || "",
        q22_income: d.q22_income || "",
        sp_certainty: d.q19_sp_certainty ?? "",
        phone_payment: d.q13_phone_payment || "",
        survey_version: d.survey_version || "v6"
      });
    });
  });

  if (!rowsAsObjects.length) return;

  const rows = rowsAsObjects.map(obj =>
    currentHeaders.map(h =>
      Object.prototype.hasOwnProperty.call(obj, h) ? clean_(obj[h]) : ""
    )
  );

  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, currentHeaders.length).setValues(rows);
}

function ensureHeaders_(sheet, requiredHeaders) {
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, requiredHeaders.length).setValues([requiredHeaders]);
    styleHeader_(sheet, requiredHeaders.length);
    return;
  }

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const missing = requiredHeaders.filter(h => headers.indexOf(h) === -1);
  if (missing.length) {
    sheet.getRange(1, headers.length + 1, 1, missing.length).setValues([missing]);
    sheet.getRange(1, headers.length + 1, 1, missing.length)
      .setFontWeight("bold")
      .setBackground("#DCE6F1");
  }
}

function styleHeader_(sheet, count) {
  sheet.getRange(1, 1, 1, count)
    .setFontWeight("bold")
    .setBackground("#DCE6F1");
  sheet.setFrozenRows(1);
}

/* Public-safety: stop typed text being run as a spreadsheet formula, and cap its length. */
function clean_(v) {
  if (typeof v !== "string") return v;
  v = v.slice(0, 500);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function slug_(s) {
  return String(s)
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "_")
    .replace(/^_+|_+$/g, "");
}

const BARRIERS_ = [
  "I prefer my current transport mode",
  "Cost would be too high",
  "I am not comfortable riding one",
  "Weather conditions",
  "Difficulty carrying passengers/belongings",
  "Theft/security concerns",
  "Fear of road accidents",
  "Clothing or social acceptance",
  "Vehicles may not be available when needed",
  "Lack of a suitable riding route",
  "Other",
  "None"
];

/* Q3 purpose: v7 sends an array; older versions sent one string. */
function purposeList_(d) {
  if (Array.isArray(d.q3_purpose)) return d.q3_purpose.map(String);
  return d.q3_purpose ? [String(d.q3_purpose)] : [];
}

const PURPOSES_ = [
  "Work/office",
  "Education",
  "Business",
  "Shopping/personal errands",
  "Medical",
  "Recreation/social activities",
  "Other"
];
