/**
 * IDC4 Construction Project Dashboard — Google Sheets + Google Drive Backend
 *
 * วิธีอัปเดต (ถ้าเคย Deploy แล้วและอยากใช้ URL เดิม):
 * 1. เปิด Google Sheet -> Extensions -> Apps Script
 * 2. ลบโค้ดเดิมออกทั้งหมด แล้ววางโค้ดไฟล์นี้ลงไป -> กด Save
 * 3. กด Deploy -> Manage deployments -> กดรูปดินสอ (Edit)
 * 4. ช่อง Version เลือก "New version" -> กด Deploy
 * 5. หากมีหน้าต่างขอสิทธิ์ Google Drive (Authorize access) ให้กดอนุญาตครั้งเดียว
 */

const TASKS_SHEET = "Tasks";
const SNAPSHOTS_SHEET = "Snapshots";
const PHOTO_FOLDER_NAME = "IDC4_Site_Photos";
// (ไม่บังคับ) หากต้องการบังคับใช้โฟลเดอร์ Google Drive เดิม ให้วาง Folder ID ตรงนี้
const PHOTO_FOLDER_ID = "";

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

function getOrCreatePhotoFolder_(taskId) {
  let root;
  if (PHOTO_FOLDER_ID) {
    root = DriveApp.getFolderById(PHOTO_FOLDER_ID);
  } else {
    const folders = DriveApp.getFoldersByName(PHOTO_FOLDER_NAME);
    if (folders.hasNext()) {
      root = folders.next();
    } else {
      root = DriveApp.createFolder(PHOTO_FOLDER_NAME);
      try {
        root.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      } catch (e) {}
    }
  }
  const safeTask = String(taskId || "GENERAL").replace(/[^a-zA-Z0-9_-]/g, "_");
  const subFolders = root.getFoldersByName(safeTask);
  if (subFolders.hasNext()) return subFolders.next();
  const sub = root.createFolder(safeTask);
  try {
    sub.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {}
  return sub;
}

function sanitizePhotosForSheet_(photos) {
  if (!Array.isArray(photos)) return [];
  return photos
    .filter(p => p && (p.url || p.driveFileId || p.dataUrl))
    .map(p => {
      // If photo is stored in Google Drive, strip heavy base64 dataUrl so cell stays tiny
      if (p.url || p.driveFileId) {
        return {
          name: String(p.name || "site-photo.jpg"),
          url: String(p.url || ""),
          viewUrl: String(p.viewUrl || ""),
          driveFileId: String(p.driveFileId || ""),
          uploadedAt: String(p.uploadedAt || "")
        };
      }
      return p;
    });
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
    const cleaned = sanitizePhotosForSheet_(t.photos);
    const raw = JSON.stringify(cleaned);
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
      driveEnabled: true,
      updatedAt: new Date().toISOString()
    });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message || err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const bodyText = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const payload = JSON.parse(bodyText);
    const action = String(payload.action || "saveAll");

    // Upload a single site progress photo to Google Drive and return shareable link
    if (action === "uploadPhoto" && payload.dataUrl) {
      const m = String(payload.dataUrl).match(/^data:([^;]+);base64,(.+)$/);
      if (!m) return jsonOut_({ ok: false, error: "Invalid image dataUrl" });
      const mimeType = m[1] || "image/jpeg";
      const bytes = Utilities.base64Decode(m[2]);
      const rawName = String(payload.name || "site-photo.jpg").replace(/[^a-zA-Z0-9._-]/g, "_");
      const safeTask = String(payload.taskId || "TASK").replace(/[^a-zA-Z0-9_-]/g, "_");
      const fname = safeTask + "_" + new Date().getTime() + "_" + rawName;

      const blob = Utilities.newBlob(bytes, mimeType, fname);
      const folder = getOrCreatePhotoFolder_(safeTask);
      const file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      const fileId = file.getId();

      return jsonOut_({
        ok: true,
        action: action,
        photo: {
          name: String(payload.name || rawName),
          driveFileId: fileId,
          url: "https://drive.google.com/thumbnail?id=" + fileId + "&sz=w1600",
          viewUrl: "https://drive.google.com/file/d/" + fileId + "/view",
          uploadedAt: String(payload.uploadedAt || new Date().toISOString().slice(0, 10))
        }
      });
    }

    // Delete a Drive photo when removed from a task
    if (action === "deletePhoto" && payload.driveFileId) {
      try {
        const f = DriveApp.getFileById(String(payload.driveFileId));
        f.setTrashed(true);
      } catch (err) {}
      return jsonOut_({ ok: true, action: action });
    }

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
