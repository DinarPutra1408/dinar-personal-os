/*************************************************
 * DINAR PERSONAL OS - GOOGLE APPS SCRIPT API
 *************************************************/

const TIMEZONE = "Asia/Jakarta";

const TASK_HEADERS = [
  "id",
  "title",
  "description",
  "status",
  "priority",
  "tags",
  "deadline",
  "estimatedMinutes",
  "createdAt",
  "updatedAt",
  "completedAt",
  "deadlineTime"
];

const TX_HEADERS = [
  "id",
  "date",
  "type",
  "category",
  "amount",
  "note",
  "createdAt",
  "updatedAt"
];

const TARGET_HEADERS = [
  "id",
  "date",
  "activity",
  "targetMinutes",
  "createdAt",
  "updatedAt"
];

const LOG_HEADERS = [
  "id",
  "date",
  "activity",
  "durationMinutes",
  "note",
  "createdAt"
];


/*************************************************
 * GET
 *************************************************/

function doGet() {
  return error_(new Error("GET tidak didukung. Gunakan POST."));
}


/*************************************************
 * POST
 *************************************************/

function doPost(e) {
  try {

    if (!e || !e.postData || !e.postData.contents) {
      throw new Error("Request body kosong.");
    }

    const body = JSON.parse(e.postData.contents);

    assertAuth_(body.token);

    const action = body.action;

    if (!action) {
      throw new Error("Action wajib diisi.");
    }

    switch (action) {

      /* READ */
      case "bootstrap":
        return ok_(bootstrap_());

      case "tasks":
        return ok_(read_("Tasks"));

      case "transactions":
        return ok_(read_("Transactions"));

      case "targets":
        return ok_(read_("DailyTargets"));

      case "timeLogs":
        return ok_(read_("TimeLogs"));

      case "dashboard":
        return ok_(getDashboard_());

      case "ping":
        return ok_({
          message: "Dinar Personal OS API aktif",
          timestamp: nowIso_()
        });

      /* TASK */
      case "createTask":
        return ok_(createTask_(body.task));

      case "updateTask":
        return ok_(updateTask_(body.id, body.patch || {}));

      case "deleteTask":
        return ok_(deleteTask_(body.id));


      /* AGENDA / GOOGLE CALENDAR */
      case "agenda":
        return ok_(agenda_(body));

      case "createAgenda":
        return ok_(createAgenda_(body.event));

      case "updateAgenda":
        return ok_(updateAgenda_(body.id, body.event));

      case "deleteAgenda":
        return ok_(deleteAgenda_(body.id));

      case "setAgendaDone":
        return ok_(setAgendaDone_(body.id, body.date, body.done));

      case "syncCalendar":
        return ok_(syncAllTasks_());

      case "setCalendar":
        return ok_(setCalendar_(body.calendarId));


      /* TRANSACTION */
      case "createTransaction":
        return ok_(createTransaction_(body.transaction));

      case "updateTransaction":
        return ok_(updateTransaction_(body.id, body.patch || {}));

      case "deleteTransaction":
        return ok_(deleteById_("Transactions", body.id));


      /* DAILY TARGET */
      case "upsertDailyTarget":
        return ok_(upsertDailyTarget_(body.target));

      case "updateDailyTarget":
        return ok_(updateDailyTarget_(body.id, body.patch || {}));

      case "deleteDailyTarget":
        return ok_(deleteById_("DailyTargets", body.id));


      /* TIME LOG */
      case "addTimeLog":
        return ok_(addTimeLog_(body.log));

      case "updateTimeLog":
        return ok_(updateTimeLog_(body.id, body.patch || {}));

      case "deleteTimeLog":
        return ok_(deleteById_("TimeLogs", body.id));


      default:
        throw new Error("POST action tidak dikenal: " + action);
    }

  } catch (err) {
    return error_(err);
  }
}


/*************************************************
 * SETUP DATABASE
 *************************************************/

function setup() {

  const props = PropertiesService.getScriptProperties();

  const sheetId = props.getProperty("SHEET_ID");
  const apiToken = props.getProperty("API_TOKEN");

  if (!sheetId) {
    throw new Error(
      "SHEET_ID belum diisi di Project Settings → Script Properties."
    );
  }

  if (!apiToken) {
    throw new Error(
      "API_TOKEN belum diisi di Project Settings → Script Properties."
    );
  }

  const ss = SpreadsheetApp.openById(sheetId);

  ss.setSpreadsheetTimeZone(TIMEZONE);

  ensureSheet_("Tasks", TASK_HEADERS);
  ensureSheet_("Transactions", TX_HEADERS);
  ensureSheet_("DailyTargets", TARGET_HEADERS);
  ensureSheet_("TimeLogs", LOG_HEADERS);

  formatDatabase_();

  Logger.log("Setup database berhasil.");

  return "Setup Dinar Personal OS selesai.";
}


/*************************************************
 * BOOTSTRAP
 *************************************************/

function bootstrap_() {

  const tasks = read_("Tasks")
    .map(row => ({
      ...row,
      estimatedMinutes: Number(row.estimatedMinutes || 0)
    }));

  const transactions = read_("Transactions")
    .map(row => ({
      ...row,
      amount: Number(row.amount || 0)
    }));

  const targets = read_("DailyTargets")
    .map(row => ({
      ...row,
      targetMinutes: Number(row.targetMinutes || 0)
    }));

  const timeLogs = read_("TimeLogs")
    .map(row => ({
      ...row,
      durationMinutes: Number(row.durationMinutes || 0)
    }));

  return {
    tasks,
    transactions,
    targets,
    timeLogs,
    dashboard: dashboard_(
      tasks,
      transactions,
      targets,
      timeLogs
    )
  };
}


/*************************************************
 * DASHBOARD
 *************************************************/

function getDashboard_() {

  const tasks = read_("Tasks");

  const transactions = read_("Transactions");

  const targets = read_("DailyTargets");

  const logs = read_("TimeLogs");

  return dashboard_(
    tasks,
    transactions,
    targets,
    logs
  );
}


function dashboard_(tasks, txs, targets, logs) {

  const today = today_();

  const income = txs
    .filter(x => String(x.type).toUpperCase() === "INCOME")
    .reduce((sum, x) => {
      return sum + Number(x.amount || 0);
    }, 0);

  const expense = txs
    .filter(x => String(x.type).toUpperCase() === "EXPENSE")
    .reduce((sum, x) => {
      return sum + Number(x.amount || 0);
    }, 0);

  const todo = tasks.filter(
    x => x.status === "TODO"
  ).length;

  const doing = tasks.filter(
    x => x.status === "DOING"
  ).length;

  const done = tasks.filter(
    x => x.status === "DONE"
  ).length;

  const minutesToday = logs
    .filter(x => String(x.date) === today)
    .reduce((sum, x) => {
      return sum + Number(x.durationMinutes || 0);
    }, 0);

  const targetsToday = targets.filter(
    x => String(x.date) === today
  );

  const active = todo + doing;

  const totalTasks = tasks.length;

  const taskCompletion =
    totalTasks > 0
      ? Math.round((done / totalTasks) * 100)
      : 0;

  return {
    today,

    task: {
      total: totalTasks,
      todo,
      doing,
      done,
      active,
      completionPercentage: taskCompletion
    },

    finance: {
      income,
      expense,
      balance: income - expense
    },

    daily: {
      minutesToday,
      hoursToday: Number(
        (minutesToday / 60).toFixed(2)
      ),
      targetCount: targetsToday.length
    }
  };
}


/*************************************************
 * TASK
 *************************************************/

function createTask_(task) {

  if (!task) {
    throw new Error("Data task kosong.");
  }

  const title = cleanString_(task.title);

  if (!title) {
    throw new Error("Judul task wajib diisi.");
  }

  const status =
    String(task.status || "TODO").toUpperCase();

  const priority =
    String(task.priority || "MEDIUM").toUpperCase();

  validateTaskStatus_(status);

  validatePriority_(priority);

  const now = nowIso_();

  const row = {

    id: Utilities.getUuid(),

    title,

    description:
      cleanString_(task.description),

    status,

    priority,

    tags:
      cleanString_(task.tags),

    deadline:
      cleanString_(task.deadline),

    estimatedMinutes:
      positiveNumber_(
        task.estimatedMinutes,
        0
      ),

    createdAt: now,

    updatedAt: now,

    completedAt:
      status === "DONE"
        ? now
        : "",

    deadlineTime:
      task.deadline ? cleanTime_(task.deadlineTime) : ""
  };

  ensureTaskTimeColumn_();
  append_("Tasks", TASK_HEADERS, row);

  syncTaskEvent_(row);

  return row;
}


function updateTask_(id, patch) {

  requireId_(id);

  const existing = getById_("Tasks", id);

  if (!existing) {
    throw new Error("Task tidak ditemukan.");
  }

  const allowed = [
    "title",
    "description",
    "status",
    "priority",
    "tags",
    "deadline",
    "estimatedMinutes",
    "deadlineTime"
  ];

  patch = pickAllowed_(patch, allowed);

  if ("deadlineTime" in patch) {
    ensureTaskTimeColumn_();
    patch.deadlineTime = cleanTime_(patch.deadlineTime);
  }

  if ("deadline" in patch && !cleanString_(patch.deadline)) {
    patch.deadlineTime = "";
  }

  if ("title" in patch) {

    patch.title = cleanString_(patch.title);

    if (!patch.title) {
      throw new Error(
        "Judul task tidak boleh kosong."
      );
    }
  }

  if ("status" in patch) {

    patch.status =
      String(patch.status).toUpperCase();

    validateTaskStatus_(patch.status);

    if (
      patch.status === "DONE" &&
      existing.status !== "DONE"
    ) {
      patch.completedAt = nowIso_();
    }

    if (patch.status !== "DONE") {
      patch.completedAt = "";
    }
  }

  if ("priority" in patch) {

    patch.priority =
      String(patch.priority).toUpperCase();

    validatePriority_(patch.priority);
  }

  if ("estimatedMinutes" in patch) {

    patch.estimatedMinutes =
      positiveNumber_(
        patch.estimatedMinutes,
        0
      );
  }

  patch.updatedAt = nowIso_();

  const updated = updateById_(
    "Tasks",
    id,
    patch
  );

  syncTaskEvent_(updated);

  return updated;
}


function deleteTask_(id) {

  removeTaskEvent_(id);

  return deleteById_("Tasks", id);
}


/*************************************************
 * TRANSACTION
 *************************************************/

function createTransaction_(tx) {

  if (!tx) {
    throw new Error(
      "Data transaksi kosong."
    );
  }

  const date = cleanString_(tx.date);

  const category =
    cleanString_(tx.category);

  const type =
    String(tx.type || "")
      .toUpperCase();

  const amount =
    Number(tx.amount || 0);

  if (!date) {
    throw new Error(
      "Tanggal transaksi wajib."
    );
  }

  if (!category) {
    throw new Error(
      "Kategori transaksi wajib."
    );
  }

  validateTransactionType_(type);

  if (
    !Number.isFinite(amount) ||
    amount <= 0
  ) {
    throw new Error(
      "Nominal transaksi harus lebih dari 0."
    );
  }

  const now = nowIso_();

  const row = {

    id: Utilities.getUuid(),

    date,

    type,

    category,

    amount,

    note:
      cleanString_(tx.note),

    createdAt: now,

    updatedAt: now
  };

  append_(
    "Transactions",
    TX_HEADERS,
    row
  );

  return row;
}


function updateTransaction_(id, patch) {

  requireId_(id);

  const allowed = [
    "date",
    "type",
    "category",
    "amount",
    "note"
  ];

  patch = pickAllowed_(
    patch,
    allowed
  );

  if ("type" in patch) {

    patch.type =
      String(patch.type).toUpperCase();

    validateTransactionType_(
      patch.type
    );
  }

  if ("amount" in patch) {

    patch.amount =
      Number(patch.amount);

    if (
      !Number.isFinite(patch.amount) ||
      patch.amount <= 0
    ) {
      throw new Error(
        "Nominal transaksi harus lebih dari 0."
      );
    }
  }

  patch.updatedAt = nowIso_();

  return updateById_(
    "Transactions",
    id,
    patch
  );
}


/*************************************************
 * DAILY TARGET
 *************************************************/

function upsertDailyTarget_(target) {

  if (!target) {
    throw new Error(
      "Data target kosong."
    );
  }

  const date =
    cleanString_(target.date);

  const activity =
    cleanString_(target.activity);

  const targetMinutes =
    positiveNumber_(
      target.targetMinutes,
      0
    );

  if (!date) {
    throw new Error(
      "Tanggal target wajib."
    );
  }

  if (!activity) {
    throw new Error(
      "Aktivitas wajib."
    );
  }

  if (targetMinutes <= 0) {
    throw new Error(
      "Target menit harus lebih dari 0."
    );
  }

  const rows =
    read_("DailyTargets");

  const existing =
    rows.find(row =>
      String(row.date) === date &&
      String(row.activity)
        .toLowerCase() ===
      activity.toLowerCase()
    );

  const now = nowIso_();

  if (existing) {

    return updateById_(
      "DailyTargets",
      existing.id,
      {
        targetMinutes,
        updatedAt: now
      }
    );
  }

  const row = {

    id: Utilities.getUuid(),

    date,

    activity,

    targetMinutes,

    createdAt: now,

    updatedAt: now
  };

  append_(
    "DailyTargets",
    TARGET_HEADERS,
    row
  );

  return row;
}


function updateDailyTarget_(id, patch) {

  requireId_(id);

  const allowed = [
    "date",
    "activity",
    "targetMinutes"
  ];

  patch =
    pickAllowed_(patch, allowed);

  if ("targetMinutes" in patch) {

    patch.targetMinutes =
      positiveNumber_(
        patch.targetMinutes,
        0
      );
  }

  patch.updatedAt =
    nowIso_();

  return updateById_(
    "DailyTargets",
    id,
    patch
  );
}


/*************************************************
 * TIME LOG
 *************************************************/

function addTimeLog_(log) {

  if (!log) {
    throw new Error(
      "Data time log kosong."
    );
  }

  const date =
    cleanString_(log.date);

  const activity =
    cleanString_(log.activity);

  const durationMinutes =
    positiveNumber_(
      log.durationMinutes,
      0
    );

  if (!date) {
    throw new Error(
      "Tanggal aktivitas wajib."
    );
  }

  if (!activity) {
    throw new Error(
      "Nama aktivitas wajib."
    );
  }

  if (durationMinutes <= 0) {
    throw new Error(
      "Durasi harus lebih dari 0 menit."
    );
  }

  const row = {

    id: Utilities.getUuid(),

    date,

    activity,

    durationMinutes,

    note:
      cleanString_(log.note),

    createdAt:
      nowIso_()
  };

  append_(
    "TimeLogs",
    LOG_HEADERS,
    row
  );

  return row;
}


function updateTimeLog_(id, patch) {

  requireId_(id);

  const allowed = [
    "date",
    "activity",
    "durationMinutes",
    "note"
  ];

  patch =
    pickAllowed_(patch, allowed);

  if (
    "durationMinutes" in patch
  ) {

    patch.durationMinutes =
      positiveNumber_(
        patch.durationMinutes,
        0
      );
  }

  return updateById_(
    "TimeLogs",
    id,
    patch
  );
}


/*************************************************
 * AUTH
 *************************************************/

function assertAuth_(token) {

  const expected =
    PropertiesService
      .getScriptProperties()
      .getProperty("API_TOKEN");

  if (!expected) {
    throw new Error(
      "API_TOKEN belum disetting."
    );
  }

  if (!token) {
    throw new Error(
      "API token tidak dikirim."
    );
  }

  if (
    String(token) !==
    String(expected)
  ) {
    throw new Error(
      "Unauthorized"
    );
  }
}


/*************************************************
 * SPREADSHEET
 *************************************************/

function ss_() {

  const id =
    PropertiesService
      .getScriptProperties()
      .getProperty("SHEET_ID");

  if (!id) {
    throw new Error(
      "SHEET_ID belum diisi."
    );
  }

  try {

    return SpreadsheetApp
      .openById(id);

  } catch (err) {

    throw new Error(
      "Spreadsheet tidak dapat dibuka. Cek SHEET_ID dan permission."
    );
  }
}


function sheet_(name) {

  const sh =
    ss_().getSheetByName(name);

  if (!sh) {
    throw new Error(
      "Sheet '" +
      name +
      "' belum tersedia. Jalankan setup()."
    );
  }

  return sh;
}


/*************************************************
 * CREATE / CHECK SHEET
 *************************************************/

function ensureSheet_(name, headers) {

  const spreadsheet = ss_();

  let sh =
    spreadsheet.getSheetByName(name);

  if (!sh) {
    sh =
      spreadsheet.insertSheet(name);
  }

  if (sh.getLastRow() === 0) {

    sh.getRange(
      1,
      1,
      1,
      headers.length
    ).setValues([headers]);

  } else {

    const currentHeaders =
      sh.getRange(
        1,
        1,
        1,
        headers.length
      )
      .getValues()[0]
      .map(String);

    const incorrect =
      headers.some(
        (header, i) =>
          currentHeaders[i] !== header
      );

    if (incorrect) {

      sh.getRange(
        1,
        1,
        1,
        headers.length
      ).setValues([headers]);
    }
  }

  sh.setFrozenRows(1);

  sh.getRange(
    1,
    1,
    1,
    headers.length
  )
  .setFontWeight("bold")
  .setBackground("#111827")
  .setFontColor("#ffffff");
}


/*************************************************
 * READ
 *************************************************/

function read_(name) {

  const sh =
    sheet_(name);

  const lastRow =
    sh.getLastRow();

  const lastColumn =
    sh.getLastColumn();

  if (
    lastRow < 2 ||
    lastColumn < 1
  ) {
    return [];
  }

  const range =
    sh.getRange(
      1,
      1,
      lastRow,
      lastColumn
    );

  const values = range.getValues();
  const display = range.getDisplayValues();

  const headers =
    values[0]
      .map(x => String(x).trim());

  if (
    !headers.includes("id")
  ) {
    throw new Error(
      "Kolom id tidak ditemukan pada sheet " +
      name
    );
  }

  return values
    .map((row, r) => ({ row, shown: display[r] }))
    .slice(1)
    .filter(({ row }) =>
      row.some(value =>
        value !== "" &&
        value !== null
      )
    )
    .map(({ row, shown }) => {

      const object = {};

      headers.forEach(
        (header, index) => {

          if (header) {
            object[header] =
              cellValue_(header, row[index], shown[index]);
          }
        }
      );

      return object;
    });
}


/*************************************************
 * KOLOM JAM (disimpan sebagai teks "HH:mm")
 *************************************************/

const TIME_COLUMNS_ = { deadlineTime: true };

/**
 * Ambil "HH:mm" dari teks/tampilan sel ("14:00", "14:00:00", "14.00.00").
 */
function timeText_(value) {

  const m = String(value == null ? "" : value)
    .trim()
    .match(/^(\d{1,2})[:.](\d{2})/);

  if (!m || Number(m[1]) > 23 || Number(m[2]) > 59) return "";

  return ("0" + Number(m[1])).slice(-2) + ":" + m[2];
}


/**
 * Nilai sel untuk API. Kolom jam dibaca dari tampilan sel supaya tidak
 * bergeser karena zona waktu tanggal 1899.
 */
function cellValue_(header, value, shown) {

  if (TIME_COLUMNS_[header]) {
    return timeText_(value instanceof Date ? shown : value);
  }

  return normalize_(value);
}


/**
 * Nilai yang ditulis ke sel: kolom jam diberi awalan ' supaya
 * Google Sheets menyimpannya sebagai teks, bukan waktu.
 */
function cellWrite_(header, value) {

  if (TIME_COLUMNS_[header]) {
    const t = timeText_(value);
    return t ? "'" + t : "";
  }

  return value;
}


/*************************************************
 * APPEND
 *************************************************/

function append_(
  name,
  headers,
  object
) {

  const lock =
    LockService
      .getScriptLock();

  lock.waitLock(10000);

  try {

    const sh =
      sheet_(name);

    const values =
      headers.map(
        header =>
          cellWrite_(
            header,
            object[header] !== undefined
              ? object[header]
              : ""
          )
      );

    sh.appendRow(values);

  } finally {

    lock.releaseLock();
  }
}


/*************************************************
 * GET BY ID
 *************************************************/

function getById_(name, id) {

  requireId_(id);

  const data =
    read_(name);

  return (
    data.find(
      row =>
        String(row.id) ===
        String(id)
    ) || null
  );
}


/*************************************************
 * UPDATE
 *************************************************/

function updateById_(
  name,
  id,
  patch
) {

  requireId_(id);

  const lock =
    LockService
      .getScriptLock();

  lock.waitLock(10000);

  try {

    const sh =
      sheet_(name);

    const lastRow =
      sh.getLastRow();

    const lastColumn =
      sh.getLastColumn();

    if (lastRow < 2) {
      throw new Error(
        "Data tidak ditemukan."
      );
    }

    const range =
      sh.getRange(
        1,
        1,
        lastRow,
        lastColumn
      );

    const values = range.getValues();
    const display = range.getDisplayValues();

    const headers =
      values[0].map(
        value =>
          String(value).trim()
      );

    const idCol =
      headers.indexOf("id");

    if (idCol === -1) {
      throw new Error(
        "Kolom id tidak ditemukan."
      );
    }

    for (
      let i = 1;
      i < values.length;
      i++
    ) {

      if (
        String(values[i][idCol]) ===
        String(id)
      ) {

        // Kolom jam lama (tersimpan sebagai waktu) dibaca dari tampilannya.
        headers.forEach((header, c) => {
          if (TIME_COLUMNS_[header]) {
            values[i][c] = cellValue_(header, values[i][c], display[i][c]);
          }
        });

        Object.keys(patch)
          .forEach(key => {

            const column =
              headers.indexOf(key);

            if (column >= 0) {
              values[i][column] =
                patch[key];
            }
          });

        sh.getRange(
          i + 1,
          1,
          1,
          headers.length
        ).setValues([
          values[i].map((value, c) => cellWrite_(headers[c], value))
        ]);

        const output = {};

        headers.forEach(
          (header, j) => {

            if (header) {
              output[header] =
                cellValue_(header, values[i][j], display[i][j]);
            }
          }
        );

        return output;
      }
    }

    throw new Error(
      "Data dengan ID tersebut tidak ditemukan."
    );

  } finally {

    lock.releaseLock();
  }
}


/*************************************************
 * DELETE
 *************************************************/

function deleteById_(
  name,
  id
) {

  requireId_(id);

  const lock =
    LockService
      .getScriptLock();

  lock.waitLock(10000);

  try {

    const sh =
      sheet_(name);

    const lastRow =
      sh.getLastRow();

    if (lastRow < 2) {
      return false;
    }

    const values =
      sh.getDataRange()
        .getValues();

    const headers =
      values[0]
        .map(String);

    const idCol =
      headers.indexOf("id");

    if (idCol === -1) {
      throw new Error(
        "Kolom id tidak ditemukan."
      );
    }

    for (
      let i = 1;
      i < values.length;
      i++
    ) {

      if (
        String(values[i][idCol]) ===
        String(id)
      ) {

        sh.deleteRow(i + 1);

        return true;
      }
    }

    return false;

  } finally {

    lock.releaseLock();
  }
}


/*************************************************
 * FORMAT DATABASE
 *************************************************/

function formatDatabase_() {

  formatHeader_(
    "Tasks",
    TASK_HEADERS.length
  );

  formatHeader_(
    "Transactions",
    TX_HEADERS.length
  );

  formatHeader_(
    "DailyTargets",
    TARGET_HEADERS.length
  );

  formatHeader_(
    "TimeLogs",
    LOG_HEADERS.length
  );
}


function formatHeader_(
  name,
  columnCount
) {

  const sh =
    sheet_(name);

  sh.setFrozenRows(1);

  sh.getRange(
    1,
    1,
    1,
    columnCount
  )
  .setFontWeight("bold")
  .setBackground("#111827")
  .setFontColor("#ffffff");

  sh.autoResizeColumns(
    1,
    columnCount
  );
}


/*************************************************
 * VALIDATION
 *************************************************/

function validateTaskStatus_(
  value
) {

  const allowed = [
    "TODO",
    "DOING",
    "DONE"
  ];

  if (
    !allowed.includes(value)
  ) {

    throw new Error(
      "Status task harus TODO, DOING, atau DONE."
    );
  }
}


function validatePriority_(
  value
) {

  const allowed = [
    "LOW",
    "MEDIUM",
    "HIGH",
    "URGENT"
  ];

  if (
    !allowed.includes(value)
  ) {

    throw new Error(
      "Priority harus LOW, MEDIUM, HIGH, atau URGENT."
    );
  }
}


function validateTransactionType_(
  value
) {

  const allowed = [
    "INCOME",
    "EXPENSE"
  ];

  if (
    !allowed.includes(value)
  ) {

    throw new Error(
      "Type transaksi harus INCOME atau EXPENSE."
    );
  }
}


/*************************************************
 * UTILITIES
 *************************************************/

/**
 * "HH:mm" atau "" (jam deadline task, opsional).
 */
function cleanTime_(value) {

  const text = cleanString_(value);

  if (!text) return "";

  const m = text.match(/^(\d{1,2})[:.](\d{2})/);

  if (!m || Number(m[1]) > 23 || Number(m[2]) > 59) {
    throw new Error("Format jam deadline harus JJ:MM, misalnya 14:00.");
  }

  return ("0" + Number(m[1])).slice(-2) + ":" + m[2];
}


/**
 * Pastikan sheet Tasks punya kolom deadlineTime (berformat teks,
 * supaya "14:00" tidak diubah Google Sheets jadi nilai waktu).
 */
function ensureTaskTimeColumn_() {

  const sh = sheet_("Tasks");
  const col = TASK_HEADERS.indexOf("deadlineTime") + 1;
  const current = String(sh.getRange(1, col).getValue()).trim();

  if (current === "deadlineTime") return;

  if (current) {
    console.warn("Kolom " + col + " sheet Tasks sudah dipakai: " + current);
    return;
  }

  sh.getRange(1, col).setValue("deadlineTime");
  sh.getRange(1, col, sh.getMaxRows(), 1).setNumberFormat("@");
}


let SHEET_TZ_CACHE_ = null;

/**
 * Zona waktu spreadsheet (dipakai untuk membaca sel jam). Selalu string.
 */
function sheetTimeZone_() {

  if (SHEET_TZ_CACHE_) return SHEET_TZ_CACHE_;

  let tz = "";

  try {
    tz = String(ss_().getSpreadsheetTimeZone() || "");
  } catch (err) {
    tz = "";
  }

  SHEET_TZ_CACHE_ = tz && tz !== "null" && tz !== "undefined" ? tz : TIMEZONE;
  return SHEET_TZ_CACHE_;
}


function normalize_(value) {

  // Sel berisi jam saja dibaca Sheets sebagai tanggal 1899-12-30.
  // Tidak boleh pernah menggagalkan pembacaan data.
  if (
    value instanceof Date &&
    value.getFullYear() < 1900
  ) {
    try {
      return Utilities.formatDate(value, sheetTimeZone_(), "HH:mm");
    } catch (err) {
      return "";
    }
  }

  if (
    value instanceof Date
  ) {

    return Utilities.formatDate(
      value,
      TIMEZONE,
      "yyyy-MM-dd"
    );
  }

  return value;
}


function nowIso_() {
  return new Date()
    .toISOString();
}


function today_() {

  return Utilities
    .formatDate(
      new Date(),
      TIMEZONE,
      "yyyy-MM-dd"
    );
}


function cleanString_(
  value
) {

  if (
    value === null ||
    value === undefined
  ) {
    return "";
  }

  return String(value)
    .trim();
}


function positiveNumber_(
  value,
  fallback
) {

  const n =
    Number(value);

  if (
    !Number.isFinite(n) ||
    n < 0
  ) {
    return fallback;
  }

  return n;
}


function requireId_(id) {

  if (
    id === null ||
    id === undefined ||
    String(id).trim() === ""
  ) {

    throw new Error(
      "ID wajib diisi."
    );
  }
}


function pickAllowed_(
  object,
  allowed
) {

  const output = {};

  Object.keys(
    object || {}
  ).forEach(key => {

    if (
      allowed.includes(key)
    ) {

      output[key] =
        object[key];
    }
  });

  return output;
}


/*************************************************
 * GOOGLE CALENDAR: AGENDA + SINKRON DEADLINE TASK
 * -----------------------------------------------
 * Tersambung OTOMATIS: setiap kali web app memuat agenda, script
 * mencoba membuka kalender CALENDAR_ID (Script Property). Begitu bisa
 * dibuka (kalender sudah dibagikan ke akun pemilik script), sinkron
 * aktif sendiri dan semua deadline task dikirim ke kalender.
 * Matikan sinkron: Script Property CALENDAR_SYNC = false.
 *
 * Pengingat (2 kali, sama untuk task & agenda):
 * - Berjam (agenda / task dengan jam deadline) -> H-1 hari + H-3 jam.
 * - Seharian (task tanpa jam / agenda seharian) -> H-1 jam 09:00 + jam 21:00
 *   malam sebelumnya (= 3 jam sebelum hari H dimulai).
 *************************************************/

const REMINDER_ALLDAY_MIN = [15 * 60, 3 * 60];   // 00:00 - 15 jam = H-1 09:00; - 3 jam = 21:00
const REMINDER_TIMED_MIN = [24 * 60, 3 * 60];

/**
 * Jalankan SEKALI dari editor Apps Script untuk memberi izin Calendar
 * (pop-up Google). Setelah itu kalender tujuan diatur dari web.
 */
function connectCalendar() {

  // Memicu pop-up izin Calendar + email akun script.
  CalendarApp.getDefaultCalendar().getName();
  const owner = scriptOwnerEmail_();

  const status = ensureCalendar_();

  if (status.connected) {
    return "Tersambung ke kalender '" + status.calendarName + "'.";
  }

  return (
    "Izin Calendar OK (akun script: " + owner + "). " +
    "Sekarang buka web > Agenda untuk memilih kalender tujuan."
  );
}


function scriptOwnerEmail_() {

  try {
    return Session.getEffectiveUser().getEmail() || "";
  } catch (err) {
    return "";
  }
}


function editorUrl_() {

  try {
    return "https://script.google.com/d/" + ScriptApp.getScriptId() + "/edit";
  } catch (err) {
    return "";
  }
}


/**
 * Cek akses kalender; aktifkan sinkron otomatis saat pertama kali bisa.
 */
function ensureCalendar_() {

  const props = PropertiesService.getScriptProperties();
  const flag = props.getProperty("CALENDAR_SYNC");

  if (flag === "false") {
    return { connected: false, reason: "off", error: "Sinkron kalender dimatikan (CALENDAR_SYNC = false)." };
  }

  const calendarId = props.getProperty("CALENDAR_ID") || "";
  const fail = (reason, error) => ({
    connected: false,
    reason,
    shareWith: scriptOwnerEmail_(),
    calendarId,
    editorUrl: reason === "auth" ? editorUrl_() : "",
    error: String(error || "")
  });

  const isAuthError = err =>
    /does not have permission|Required permissions|authoriz/i.test(String(err && err.message || err));

  // Belum ada kalender tujuan: cek dulu izin, lalu minta dipilih di web.
  if (!calendarId) {
    try {
      CalendarApp.getDefaultCalendar();
    } catch (err) {
      return fail(isAuthError(err) ? "auth" : "pick", err && err.message || err);
    }
    return fail("pick", "Kalender tujuan belum dipilih.");
  }

  let cal;

  try {
    cal = calendar_();
  } catch (err) {
    return fail(isAuthError(err) ? "auth" : "share", err && err.message || err);
  }

  if (flag !== "true") {
    props.setProperty("CALENDAR_SYNC", "true");
    syncAllTasks_();
  }

  return { connected: true, calendarName: cal.getName(), cal };
}


/**
 * Simpan kalender tujuan dari web (pengganti isi Script Property manual).
 */
function setCalendar_(calendarId) {

  const id = cleanString_(calendarId).toLowerCase();

  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(id)) {
    throw new Error("Isi dengan alamat Gmail / ID kalender yang valid.");
  }

  const props = PropertiesService.getScriptProperties();
  props.setProperty("CALENDAR_ID", id);
  props.deleteProperty("CALENDAR_SYNC");

  const status = ensureCalendar_();
  delete status.cal;
  return status;
}


function applyReminders_(ev) {

  try {
    ev.removeAllReminders();

    if (ev.isAllDayEvent()) {
      REMINDER_ALLDAY_MIN.forEach(min => ev.addPopupReminder(min));
    } else {
      REMINDER_TIMED_MIN.forEach(min => ev.addPopupReminder(min));
    }
  } catch (err) {
    console.warn("Gagal memasang pengingat: " + err);
  }
}


function calendarOn_() {

  return (
    PropertiesService
      .getScriptProperties()
      .getProperty("CALENDAR_SYNC") === "true"
  );
}


function calendar_() {

  const id =
    PropertiesService
      .getScriptProperties()
      .getProperty("CALENDAR_ID");

  let cal = id
    ? CalendarApp.getCalendarById(id)
    : CalendarApp.getDefaultCalendar();

  // Kalender yang baru dibagikan belum ada di daftar kalender akun
  // script. Langganan otomatis (scope sama, tidak perlu authorize ulang).
  if (!cal && id) {
    try {
      cal = CalendarApp.subscribeToCalendar(id, { hidden: false });
    } catch (err) {
      console.warn("Gagal berlangganan kalender " + id + ": " + err);
    }
  }

  if (!cal) {
    throw new Error(
      "Kalender '" + id + "' tidak ditemukan. Pastikan kalender itu " +
      "dibagikan ke akun pemilik Apps Script dengan akses 'Make changes and see all event details'."
    );
  }

  return cal;
}


function parseCalendarDay_(value) {

  return Utilities.parseDate(
    String(value).slice(0, 10),
    TIMEZONE,
    "yyyy-MM-dd"
  );
}


function parseCalendarTime_(day, time) {

  return Utilities.parseDate(
    String(day).slice(0, 10) + " " + time,
    TIMEZONE,
    "yyyy-MM-dd HH:mm"
  );
}


/**
 * Buat / perbarui / hapus event all-day untuk deadline task.
 * Tidak pernah menggagalkan penyimpanan task.
 */
function syncTaskEvent_(task) {

  if (!task || !calendarOn_()) return null;

  try {

    const props = PropertiesService.getScriptProperties();
    const key = "evt_" + task.id;
    const cal = calendar_();
    const eventId = props.getProperty(key);

    let ev = eventId ? cal.getEventById(eventId) : null;

    if (!task.deadline) {
      if (ev) ev.deleteEvent();
      props.deleteProperty(key);
      return null;
    }

    const title =
      (task.status === "DONE" ? "✅ " : "📌 ") + task.title;

    const description = [
      "Task dari Dinar Personal OS",
      "Prioritas: " + (task.priority || "-"),
      "Status: " + (task.status || "-"),
      task.description ? "\n" + task.description : ""
    ].join("\n");

    // Task dengan jam deadline -> event berjam (30 menit) supaya
    // pengingat H-1 hari & H-3 jam pas dengan jam deadline-nya.
    const time = String(task.deadlineTime || "").slice(0, 5);
    const startAt = /^\d{2}:\d{2}$/.test(time)
      ? parseCalendarTime_(task.deadline, time)
      : null;
    const endAt = startAt ? new Date(startAt.getTime() + 30 * 60000) : null;

    if (ev) {
      ev.setTitle(title);
      if (startAt) {
        ev.setTime(startAt, endAt);
      } else {
        ev.setAllDayDate(parseCalendarDay_(task.deadline));
      }
      ev.setDescription(description);
    } else {
      ev = startAt
        ? cal.createEvent(title, startAt, endAt, { description })
        : cal.createAllDayEvent(title, parseCalendarDay_(task.deadline), { description });
      ev.setTag("dinarTaskId", String(task.id));
      props.setProperty(key, ev.getId());
    }

    // Task selesai tidak perlu diingatkan lagi.
    if (task.status === "DONE") {
      ev.removeAllReminders();
    } else {
      applyReminders_(ev);
    }

    return ev.getId();

  } catch (err) {

    console.warn("Sinkron kalender gagal untuk task " + task.id + ": " + err);
    return null;
  }
}


function removeTaskEvent_(taskId) {

  const props = PropertiesService.getScriptProperties();
  const key = "evt_" + taskId;
  const eventId = props.getProperty(key);

  if (!eventId) return;

  try {
    const ev = calendar_().getEventById(eventId);
    if (ev) ev.deleteEvent();
  } catch (err) {
    console.warn("Gagal menghapus event task " + taskId + ": " + err);
  }

  props.deleteProperty(key);
}


function syncAllTasks_() {

  if (!calendarOn_()) {
    const status = ensureCalendar_();
    if (!status.connected) throw new Error(status.error);
  }

  const tasks = read_("Tasks");
  let synced = 0;

  tasks.forEach(task => {
    if (syncTaskEvent_(task)) synced++;
  });

  return { synced, total: tasks.length };
}


/**
 * Event kalender (selain event deadline task)
 * dari `past` hari lalu sampai `days` hari ke depan.
 */
function agenda_(params) {

  const status = ensureCalendar_();

  if (!status.connected) {
    return {
      connected: false,
      reason: status.reason,
      shareWith: status.shareWith || "",
      calendarId: status.calendarId || "",
      editorUrl: status.editorUrl || "",
      error: status.error || "",
      events: []
    };
  }

  const cal = status.cal;
  const past = Math.min(positiveNumber_(params && params.past, 7), 90);
  const days = Math.min(positiveNumber_(params && params.days, 60), 180);
  const start = new Date(Date.now() - past * 86400000);
  const end = new Date(Date.now() + days * 86400000);
  const fmt = (d, pattern) => Utilities.formatDate(d, TIMEZONE, pattern);
  const doneMap = agendaDoneMap_();

  const events = cal.getEvents(start, end)
    .filter(ev => !ev.getTag("dinarTaskId"))
    .map(ev => {

      const allDay = ev.isAllDayEvent();

      const s = allDay
        ? ev.getAllDayStartDate()
        : ev.getStartTime();

      const e = allDay
        ? new Date(ev.getAllDayEndDate().getTime() - 86400000)
        : ev.getEndTime();

      const date = fmt(s, "yyyy-MM-dd");

      return {
        id: ev.getId(),
        title: ev.getTitle() || "(Tanpa judul)",
        date,
        done: !!doneMap[ev.getId() + "|" + date],
        endDate: fmt(e, "yyyy-MM-dd"),
        start: allDay ? "" : fmt(s, "HH:mm"),
        end: allDay ? "" : fmt(e, "HH:mm"),
        allDay,
        recurring: ev.isRecurringEvent(),
        location: ev.getLocation() || "",
        description: (ev.getDescription() || "").slice(0, 300)
      };
    });

  return {
    connected: true,
    calendarName: cal.getName(),
    events
  };
}


/*************************************************
 * STATUS SELESAI AGENDA
 * Agenda yang sudah lewat otomatis dianggap selesai (dihitung di web).
 * Tanda "selesai" manual disimpan di Script Properties per id + tanggal,
 * jadi agenda berulang pun bisa ditandai per kejadian.
 *************************************************/

const AGENDA_DONE_KEY = "AGENDA_DONE";

function agendaDoneMap_() {

  try {
    const raw = PropertiesService.getScriptProperties().getProperty(AGENDA_DONE_KEY);
    const map = raw ? JSON.parse(raw) : {};
    return map && typeof map === "object" ? map : {};
  } catch (err) {
    return {};
  }
}


function setAgendaDone_(id, date, done) {

  requireId_(id);

  const day = cleanString_(date);

  if (!/^\d{4}-\d{2}-\d{2}$/.test(day)) {
    throw new Error("Tanggal agenda tidak valid.");
  }

  const props = PropertiesService.getScriptProperties();
  const lock = LockService.getScriptLock();

  lock.waitLock(10000);

  try {

    const map = agendaDoneMap_();
    const key = String(id) + "|" + day;

    if (done) {
      map[key] = new Date().toISOString();
    } else {
      delete map[key];
    }

    // Tanda lama tidak diperlukan lagi: agenda yang sudah lewat otomatis selesai.
    const keepFrom = Utilities.formatDate(
      new Date(Date.now() - 3 * 86400000),
      TIMEZONE,
      "yyyy-MM-dd"
    );

    Object.keys(map).forEach(k => {
      if (k.split("|").pop() < keepFrom) delete map[k];
    });

    props.setProperty(AGENDA_DONE_KEY, JSON.stringify(map));

  } finally {

    lock.releaseLock();
  }

  // Agenda selesai tidak perlu diingatkan lagi (khusus agenda tidak berulang;
  // pengingat agenda berulang berlaku untuk semua kejadiannya).
  let reminders = "unchanged";

  try {

    const ev = calendarOn_() ? calendar_().getEventById(String(id)) : null;

    if (ev && !ev.getTag("dinarTaskId") && !ev.isRecurringEvent()) {
      if (done) {
        ev.removeAllReminders();
        reminders = "removed";
      } else {
        applyReminders_(ev);
        reminders = "restored";
      }
    }

  } catch (err) {

    console.warn("Gagal mengubah pengingat agenda " + id + ": " + err);
  }

  return { id: String(id), date: day, done: !!done, reminders };
}


function createAgenda_(event) {

  if (!calendarOn_()) {
    throw new Error("Kalender belum tersambung.");
  }

  const title = cleanString_(event && event.title);

  if (!title || !event.date) {
    throw new Error("Judul dan tanggal agenda wajib.");
  }

  const cal = calendar_();

  const opts = {
    description: cleanString_(event.description),
    location: cleanString_(event.location)
  };

  let ev;

  if (event.start) {

    const startAt = parseCalendarTime_(event.date, event.start);

    const endAt = event.end
      ? parseCalendarTime_(event.date, event.end)
      : new Date(startAt.getTime() + 3600000);

    if (endAt <= startAt) {
      throw new Error("Jam selesai harus setelah jam mulai.");
    }

    ev = cal.createEvent(title, startAt, endAt, opts);

  } else {

    ev = cal.createAllDayEvent(title, parseCalendarDay_(event.date), opts);
  }

  applyReminders_(ev);

  return { id: ev.getId() };
}


/**
 * Ubah agenda (judul, tanggal, jam / seharian, lokasi, catatan).
 * Agenda seharian yang lebih dari 1 hari tetap memakai endDate.
 */
function updateAgenda_(id, event) {

  requireId_(id);

  if (!calendarOn_()) {
    throw new Error("Kalender belum tersambung.");
  }

  const title = cleanString_(event && event.title);

  if (!title || !event.date) {
    throw new Error("Judul dan tanggal agenda wajib.");
  }

  const ev = calendar_().getEventById(id);

  if (!ev) {
    throw new Error("Agenda tidak ditemukan.");
  }

  if (ev.getTag("dinarTaskId")) {
    throw new Error("Ini event deadline task. Ubah lewat halaman Task.");
  }

  if (ev.isRecurringEvent()) {
    throw new Error("Agenda berulang ubah langsung di Google Calendar ya.");
  }

  if (event.start) {

    const startAt = parseCalendarTime_(event.date, event.start);

    const endAt = event.end
      ? parseCalendarTime_(event.date, event.end)
      : new Date(startAt.getTime() + 3600000);

    if (endAt <= startAt) {
      throw new Error("Jam selesai harus setelah jam mulai.");
    }

    ev.setTime(startAt, endAt);

  } else {

    const startDay = parseCalendarDay_(event.date);
    const lastDay =
      event.endDate && String(event.endDate) > String(event.date)
        ? parseCalendarDay_(event.endDate)
        : startDay;

    if (lastDay.getTime() === startDay.getTime()) {
      ev.setAllDayDate(startDay);
    } else {
      ev.setAllDayDates(startDay, new Date(lastDay.getTime() + 86400000));
    }
  }

  ev.setTitle(title);

  if ("location" in event) {
    ev.setLocation(cleanString_(event.location));
  }

  if ("description" in event) {
    ev.setDescription(cleanString_(event.description));
  }

  applyReminders_(ev);

  return { id: ev.getId() };
}


function deleteAgenda_(id) {

  requireId_(id);

  if (!calendarOn_()) {
    throw new Error("Kalender belum tersambung.");
  }

  const ev = calendar_().getEventById(id);

  if (!ev) {
    throw new Error("Agenda tidak ditemukan.");
  }

  if (ev.getTag("dinarTaskId")) {
    throw new Error("Ini event deadline task. Hapus lewat halaman Task.");
  }

  if (ev.isRecurringEvent()) {
    throw new Error("Agenda berulang hapus langsung di Google Calendar ya.");
  }

  ev.deleteEvent();

  return true;
}


/*************************************************
 * RESPONSE
 *************************************************/

function ok_(data) {

  return json_({
    ok: true,
    data
  });
}


function error_(err) {

  console.error(err);

  return json_({
    ok: false,
    error:
      String(
        err &&
        err.message
          ? err.message
          : err
      )
  });
}


function json_(object) {

  return ContentService
    .createTextOutput(
      JSON.stringify(object)
    )
    .setMimeType(
      ContentService.MimeType.JSON
    );
}
