/**
 * IDC4 Construction Project Dashboard — Google Sheets Backend (Apps Script Web App)
 *
 * วิธีติดตั้ง:
 * 1. สร้าง Google Sheet ใหม่ (เช่น "IDC4_Construction_DB")
 * 2. ไปที่ Extensions -> Apps Script
 * 3. ลบโค้ดเดิมทั้งหมด แล้ววางโค้ดไฟล์นี้ลงไป -> กด Save
 * 4. กด Deploy -> New deployment -> เลือกชนิด "Web app"
 *    - Execute as: Me
 *    - Who has access: Anyone (หรือ Anyone with Google account)
 * 5. คัดลอก Web App URL (ลงท้ายด้วย /exec)
 * 6. นำ URL ไปวางในปุ่ม "JSON / Google Sheets" บนหน้า Dashboard
 *    (หรือใส่ในตัวแปร DEFAULT_SHEETS_API_URL ในไฟล์ index.html ก่อน push ขึ้น GitHub)
 */

const TASKS_SHEET = "Tasks";
const SNAPSHOTS_SHEET = "Snapshots";

const TASK_HEADERS = [
  "id", "category", "phase", "subType", "name", "owner",
  "startWeek", "endWeek", "budget", "progress",
  "severity", "notes", "updatedAt", "photosJson"
];

const SNAP_HEADERS = [
  "week", "date", "overallActual", "overallPlan", "taskCount", "note"
];

function getOrCreateSheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.getRange(1, 1, 1, headers.length).setFontWeight("bold");
    sh.setFrozenRows(1);
  } else if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.getRange(1, 1, 1, headers.length).setFontWeight("bold");
    sh.setFrozenRows(1);
  }
  return sh;
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function readTasks_() {
  const sh = getOrCreateSheet_(TASKS_SHEET, TASK_HEADERS);
  const lastRow = sh.getLastRow();
  if (lastRow <= 1) return [];
  const values = sh.getRange(2, 1, lastRow - 1, TASK_HEADERS.length).getValues();
  const out = [];
  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    if (!String(r[0] || "").trim()) continue;
    let photos = [];
    if (r[13]) {
      try { photos = JSON.parse(String(r[13])); } catch (e) { photos = []; }
    }
    out.push({
      id: String(r[0]),
      category: String(r[1] || "โครงสร้าง"),
      phase: String(r[2] || "Installation"),
      subType: String(r[3] || ""),
      name: String(r[4] || ""),
      owner: String(r[5] || "รอระบุ"),
      startWeek: Number(r[6]) || 1,
      endWeek: Number(r[7]) || 1,
      budget: Number(r[8]) || 0,
      progress: Number(r[9]) || 0,
      severity: String(r[10] || "none"),
      notes: String(r[11] || ""),
      updatedAt: String(r[12] || ""),
      photos: Array.isArray(photos) ? photos : []
    });
  }
  return out;
}

function readSnapshots_() {
  const sh = getOrCreateSheet_(SNAPSHOTS_SHEET, SNAP_HEADERS);
  const lastRow = sh.getLastRow();
  if (lastRow <= 1) return [];
  const values = sh.getRange(2, 1, lastRow - 1, SNAP_HEADERS.length).getValues();
  const out = [];
  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    if (!r[0]) continue;
    out.push({
      week: Number(r[0]) || 1,
      date: String(r[1] || ""),
      overallActual: Number(r[2]) || 0,
      overallPlan: Number(r[3]) || 0,
      taskCount: Number(r[4]) || 0,
      note: String(r[5] || "")
    });
  }
  out.sort((a, b) => a.week - b.week);
  return out;
}

function taskToRow_(t) {
  let photosJson = "[]";
  try {
    // Google Sheet cell limit is 50,000 chars: keep metadata/URLs if oversized
    const raw = JSON.stringify(Array.isArray(t.photos) ? t.photos : []);
    photosJson = raw.length <= 45000 ? raw : "[]";
  } catch (e) {
    photosJson = "[]";
  }
  return [
    String(t.id || ""),
    String(t.category || "โครงสร้าง"),
    String(t.phase || "Installation"),
    String(t.subType || ""),
    String(t.name || ""),
    String(t.owner || "รอระบุ"),
    Number(t.startWeek) || 1,
    Number(t.endWeek) || 1,
    Number(t.budget) || 0,
    Math.max(0, Math.min(100, Number(t.progress) || 0)),
    String(t.severity || "none"),
    String(t.notes || ""),
    String(t.updatedAt || new Date().toISOString().slice(0, 10)),
    photosJson
  ];
}

function writeAllTasks_(tasks) {
  const sh = getOrCreateSheet_(TASKS_SHEET, TASK_HEADERS);
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, TASK_HEADERS.length).clearContent();
  }
  if (Array.isArray(tasks) && tasks.length > 0) {
    const rows = tasks.map(taskToRow_);
    sh.getRange(2, 1, rows.length, TASK_HEADERS.length).setValues(rows);
  }
}

function writeAllSnapshots_(snapshots) {
  const sh = getOrCreateSheet_(SNAPSHOTS_SHEET, SNAP_HEADERS);
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, SNAP_HEADERS.length).clearContent();
  }
  if (Array.isArray(snapshots) && snapshots.length > 0) {
    const sorted = snapshots.slice().sort((a, b) => Number(a.week) - Number(b.week));
    const rows = sorted.map(s => [
      Number(s.week) || 1,
      String(s.date || ""),
      Number(s.overallActual) || 0,
      Number(s.overallPlan) || 0,
      Number(s.taskCount) || 0,
      String(s.note || "")
    ]);
    sh.getRange(2, 1, rows.length, SNAP_HEADERS.length).setValues(rows);
  }
}

function doGet(e) {
  try {
    return jsonOut_({
      ok: true,
      tasks: readTasks_(),
      snapshots: readSnapshots_(),
      updatedAt: new Date().toISOString()
    });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message || err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const bodyText = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const payload = JSON.parse(bodyText);
    const action = String(payload.action || "saveAll");

    if (action === "saveAll") {
      if (Array.isArray(payload.tasks)) writeAllTasks_(payload.tasks);
      if (Array.isArray(payload.snapshots)) writeAllSnapshots_(payload.snapshots);
      return jsonOut_({ ok: true, action: action, count: (payload.tasks || []).length });
    }

    if (action === "upsertTask" && payload.task) {
      const sh = getOrCreateSheet_(TASKS_SHEET, TASK_HEADERS);
      const t = payload.task;
      const rowData = taskToRow_(t);
      const targetId = String(payload.originalId || t.id || "");
      const lastRow = sh.getLastRow();
      let foundRow = -1;
      if (lastRow > 1) {
        const ids = sh.getRange(2, 1, lastRow - 1, 1).getValues();
        for (let i = 0; i < ids.length; i++) {
          if (String(ids[i][0]) === targetId) {
            foundRow = i + 2;
            break;
          }
        }
      }
      if (foundRow > 0) {
        sh.getRange(foundRow, 1, 1, TASK_HEADERS.length).setValues([rowData]);
      } else {
        sh.appendRow(rowData);
      }
      return jsonOut_({ ok: true, action: action, id: t.id });
    }

    if (action === "updateProgress" && payload.id != null) {
      const sh = getOrCreateSheet_(TASKS_SHEET, TASK_HEADERS);
      const lastRow = sh.getLastRow();
      if (lastRow > 1) {
        const ids = sh.getRange(2, 1, lastRow - 1, 1).getValues();
        for (let i = 0; i < ids.length; i++) {
          if (String(ids[i][0]) === String(payload.id)) {
            const rowNum = i + 2;
            sh.getRange(rowNum, 10).setValue(Math.max(0, Math.min(100, Number(payload.progress) || 0)));
            sh.getRange(rowNum, 13).setValue(String(payload.updatedAt || new Date().toISOString().slice(0, 10)));
            return jsonOut_({ ok: true, action: action, id: payload.id });
          }
        }
      }
      return jsonOut_({ ok: false, error: "Task not found: " + payload.id });
    }

    if (action === "deleteTask" && payload.id != null) {
      const sh = getOrCreateSheet_(TASKS_SHEET, TASK_HEADERS);
      const lastRow = sh.getLastRow();
      if (lastRow > 1) {
        const ids = sh.getRange(2, 1, lastRow - 1, 1).getValues();
        for (let i = ids.length - 1; i >= 0; i--) {
          if (String(ids[i][0]) === String(payload.id)) {
            sh.deleteRow(i + 2);
            return jsonOut_({ ok: true, action: action, id: payload.id });
          }
        }
      }
      return jsonOut_({ ok: true, action: action, deleted: false });
    }

    if (action === "saveSnapshot" && payload.snapshot) {
      const sh = getOrCreateSheet_(SNAPSHOTS_SHEET, SNAP_HEADERS);
      const s = payload.snapshot;
      const rowData = [
        Number(s.week) || 1,
        String(s.date || ""),
        Number(s.overallActual) || 0,
        Number(s.overallPlan) || 0,
        Number(s.taskCount) || 0,
        String(s.note || "")
      ];
      const lastRow = sh.getLastRow();
      let foundRow = -1;
      if (lastRow > 1) {
        const weeks = sh.getRange(2, 1, lastRow - 1, 1).getValues();
        for (let i = 0; i < weeks.length; i++) {
          if (Number(weeks[i][0]) === Number(s.week)) {
            foundRow = i + 2;
            break;
          }
        }
      }
      if (foundRow > 0) {
        sh.getRange(foundRow, 1, 1, SNAP_HEADERS.length).setValues([rowData]);
      } else {
        sh.appendRow(rowData);
      }
      return jsonOut_({ ok: true, action: action, week: s.week });
    }

    if (action === "deleteSnapshot" && payload.week != null) {
      const sh = getOrCreateSheet_(SNAPSHOTS_SHEET, SNAP_HEADERS);
      const lastRow = sh.getLastRow();
      if (lastRow > 1) {
        const weeks = sh.getRange(2, 1, lastRow - 1, 1).getValues();
        for (let i = weeks.length - 1; i >= 0; i--) {
          if (Number(weeks[i][0]) === Number(payload.week)) {
            sh.deleteRow(i + 2);
            return jsonOut_({ ok: true, action: action, week: payload.week });
          }
        }
      }
      return jsonOut_({ ok: true, action: action, deleted: false });
    }

    return jsonOut_({ ok: false, error: "Unknown action: " + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}
