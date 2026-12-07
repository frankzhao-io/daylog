/**
 * daylog — Personal Monthly/Daily To-Do & Done Log Backend (Google Apps Script)
 * Bound to a Google Spreadsheet with 3 sheets:
 *   1. Monthly_Rules: id | day_of_month | title | active | created_at
 *   2. Daily_Todos:   id | date | title | source | rule_id | status | created_at | done_at
 *   3. Daily_Logs:    id | date | title | source | todo_id | tag | created_at
 *
 * Optional Script Properties (Project Settings -> Script Properties):
 *   - API_TOKEN: Shared secret token checked against `token` in GET/POST requests.
 *   - APP_URL:   Your GitHub Pages URL included in daily reminder emails.
 */

const SHEET_SCHEMAS = {
  Monthly_Rules: ["id", "day_of_month", "title", "active", "created_at", "rule_type", "weekdays", "interval_days", "start_date", "end_date"],
  Daily_Todos: ["id", "date", "title", "source", "rule_id", "status", "created_at", "done_at", "pinned"],
  Daily_Logs: ["id", "date", "title", "source", "todo_id", "tag", "created_at"],
};

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    assertAuthorized_(params.token || "");
    const action = params.action || "getToday";
    if (action === "ping") {
      return jsonOut_({ ok: true, service: "daylog", timestamp: new Date().toISOString() });
    }
    if (action === "getToday") {
      const dateStr = normalizeDateStr_(params.date);
      return jsonOut_(Object.assign({ ok: true }, getTodayData_(dateStr)));
    }
    if (action === "exportAll") {
      return jsonOut_(Object.assign({ ok: true }, exportAllData_()));
    }
    return jsonOut_({ ok: false, error: "Unknown GET action: " + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err.message || err) });
  }
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const body = JSON.parse(raw);
    assertAuthorized_(body.token || "");

    const action = body.action || "";
    const dateStr = normalizeDateStr_(body.date);

    switch (action) {
      case "getToday":
        return jsonOut_(Object.assign({ ok: true }, getTodayData_(dateStr)));
      case "addTodo":
        return jsonOut_(Object.assign({ ok: true }, addTodo_(dateStr, body.title)));
      case "updateTodo":
        return jsonOut_(Object.assign({ ok: true }, updateTodo_(body.id, body.title, body.pinned)));
      case "toggleTodo":
        return jsonOut_(Object.assign({ ok: true }, toggleTodo_(body.id)));
      case "skipTodo":
        return jsonOut_(Object.assign({ ok: true }, skipTodo_(body.id)));
      case "postponeTodo":
        return jsonOut_(Object.assign({ ok: true }, postponeTodo_(body.id, body.target_date)));
      case "carryOverTodos":
        return jsonOut_(Object.assign({ ok: true }, carryOverTodos_(body.ids || [], body.target_date || dateStr, body.mode || "move")));
      case "deleteTodo":
        return jsonOut_(Object.assign({ ok: true }, deleteRowById_("Daily_Todos", body.id)));
      case "addLog":
        return jsonOut_(Object.assign({ ok: true }, addLog_(dateStr, body.title, body.tag || "")));
      case "deleteLog":
        return jsonOut_(Object.assign({ ok: true }, deleteRowById_("Daily_Logs", body.id)));
      case "saveMonthlyRule":
        return jsonOut_(Object.assign({ ok: true }, saveMonthlyRule_(body)));
      case "deleteMonthlyRule":
        return jsonOut_(Object.assign({ ok: true }, deleteRowById_("Monthly_Rules", body.id)));
      default:
        return jsonOut_({ ok: false, error: "Unknown POST action: " + action });
    }
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err.message || err) });
  }
}

function assertAuthorized_(providedToken) {
  const expected = PropertiesService.getScriptProperties().getProperty("API_TOKEN");
  if (expected && String(expected).trim() !== "" && String(providedToken || "") !== String(expected).trim()) {
    throw new Error("Unauthorized: invalid token");
  }
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function ensureSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = {};
  Object.keys(SHEET_SCHEMAS).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      sh.appendRow(SHEET_SCHEMAS[name]);
      sh.setFrozenRows(1);
    } else if (sh.getLastRow() === 0) {
      sh.appendRow(SHEET_SCHEMAS[name]);
      sh.setFrozenRows(1);
    }
    sheets[name] = sh;
  });
  return sheets;
}

function readRows_(sheet, headers) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  return values.map(function (row, idx) {
    const item = { _row: idx + 2 };
    headers.forEach(function (h, c) {
      let val = row[c];
      if (val instanceof Date) {
        val = formatDate_(val);
      }
      item[h] = val;
    });
    return item;
  });
}

function formatDate_(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd");
}

function normalizeDateStr_(dateStr) {
  if (dateStr && /^\d{4}-\d{2}-\d{2}$/.test(String(dateStr))) {
    return String(dateStr);
  }
  return formatDate_(new Date());
}

function addDays_(dateStr, delta) {
  const parts = dateStr.split("-").map(Number);
  const dt = new Date(parts[0], parts[1] - 1, parts[2] + delta);
  return formatDate_(dt);
}

function genId_(prefix) {
  return prefix + "_" + Date.now().toString(36) + "_" + Math.random().toString(36).slice(2, 6);
}

function parseDateLocal_(dateStr) {
  const parts = String(dateStr).split("-").map(Number);
  return new Date(parts[0], parts[1] - 1, parts[2]);
}

function diffDays_(startStr, endStr) {
  const a = parseDateLocal_(startStr);
  const b = parseDateLocal_(endStr);
  return Math.round((b.getTime() - a.getTime()) / 86400000);
}

function isRuleTriggeredOnDate_(rule, dateStr) {
  if (!rule.active) return false;
  if (rule.start_date && dateStr < rule.start_date) return false;
  if (rule.end_date && dateStr > rule.end_date) return false;

  const rType = rule.rule_type || "monthly";
  const parts = dateStr.split("-").map(Number);
  const year = parts[0];
  const month = parts[1];
  const day = parts[2];

  if (rType === "monthly") {
    const daysInMonth = new Date(year, month, 0).getDate();
    const rDay = Number(rule.day_of_month || 1);
    return rDay === day || (rDay > daysInMonth && day === daysInMonth);
  }
  if (rType === "weekly") {
    const dow = new Date(year, month - 1, day).getDay();
    const wds = String(rule.weekdays || "").split(",").map(function (x) { return x.trim(); }).filter(Boolean);
    return wds.indexOf(String(dow)) >= 0;
  }
  if (rType === "range") {
    if (!rule.start_date || !rule.end_date) return false;
    return dateStr >= rule.start_date && dateStr <= rule.end_date;
  }
  if (rType === "interval") {
    const step = Math.max(1, Number(rule.interval_days || 1));
    const anchor = rule.start_date || (rule.created_at ? String(rule.created_at).slice(0, 10) : dateStr);
    const diff = diffDays_(anchor, dateStr);
    return diff >= 0 && (diff % step === 0);
  }
  return false;
}

function toBool_(v) {
  return v === true || String(v).toLowerCase() === "true";
}

function getTodayData_(dateStr) {
  const sheets = ensureSheets_();
  const rules = readRows_(sheets.Monthly_Rules, SHEET_SCHEMAS.Monthly_Rules).map(function (r) {
    return {
      id: String(r.id),
      day_of_month: Number(r.day_of_month || 1),
      title: String(r.title),
      active: toBool_(r.active),
      created_at: String(r.created_at || ""),
      rule_type: String(r.rule_type || "monthly"),
      weekdays: String(r.weekdays || ""),
      interval_days: Number(r.interval_days || 1),
      start_date: String(r.start_date || ""),
      end_date: String(r.end_date || ""),
    };
  });

  let todos = readRows_(sheets.Daily_Todos, SHEET_SCHEMAS.Daily_Todos);
  const existingMonthlyRuleIds = {};
  todos.forEach(function (t) {
    if (String(t.date) === dateStr && String(t.source) === "monthly" && t.rule_id) {
      existingMonthlyRuleIds[String(t.rule_id)] = true;
    }
  });

  // Materialize due recurring rules for dateStr if not yet generated
  const nowIso = new Date().toISOString();
  rules.forEach(function (rule) {
    if (isRuleTriggeredOnDate_(rule, dateStr) && !existingMonthlyRuleIds[rule.id]) {
      const newId = genId_("td");
      sheets.Daily_Todos.appendRow([newId, dateStr, rule.title, "monthly", rule.id, "pending", nowIso, "", false]);
      todos.push({
        id: newId,
        date: dateStr,
        title: rule.title,
        source: "monthly",
        rule_id: rule.id,
        status: "pending",
        created_at: nowIso,
        done_at: "",
        pinned: false,
      });
    }
  });

  const minCarryDate = addDays_(dateStr, -7);
  const realTodayStr = formatDate_(new Date());
  const todayTodos = [];
  const carryOverTodos = [];

  todos.forEach(function (t) {
    const clean = {
      id: String(t.id),
      date: String(t.date),
      title: String(t.title),
      source: String(t.source || "manual"),
      rule_id: String(t.rule_id || ""),
      status: String(t.status || "pending"),
      created_at: String(t.created_at || ""),
      done_at: String(t.done_at || ""),
      pinned: toBool_(t.pinned),
    };
    if (clean.date === dateStr && clean.status !== "archived") {
      todayTodos.push(clean);
    } else if (
      dateStr === realTodayStr &&
      clean.source !== "monthly" &&
      clean.status === "pending" &&
      clean.date < dateStr &&
      clean.date >= minCarryDate
    ) {
      carryOverTodos.push(clean);
    }
  });

  const allLogs = readRows_(sheets.Daily_Logs, SHEET_SCHEMAS.Daily_Logs).map(function (l) {
    return {
      id: String(l.id),
      date: String(l.date),
      title: String(l.title),
      source: String(l.source || "manual"),
      todo_id: String(l.todo_id || ""),
      tag: String(l.tag || ""),
      created_at: String(l.created_at || ""),
    };
  });

  const logs = allLogs.filter(function (l) { return l.date === dateStr; });
  const monthPrefix = dateStr.slice(0, 7);
  const monthLogs = allLogs
    .filter(function (l) { return l.date.slice(0, 7) === monthPrefix; })
    .sort(function (a, b) {
      if (a.date !== b.date) return a.date < b.date ? 1 : -1;
      return String(a.created_at) < String(b.created_at) ? 1 : -1;
    });
  const stats = computeStats_(allLogs, dateStr);
  const calendarDays = buildCalendarMonth_(dateStr, rules, todos, allLogs);

  rules.sort(function (a, b) {
    if (a.rule_type !== b.rule_type) return String(a.rule_type).localeCompare(String(b.rule_type));
    return a.day_of_month - b.day_of_month;
  });

  return {
    date: dateStr,
    todos: todayTodos,
    carry_over_todos: carryOverTodos,
    logs: logs,
    month_logs: monthLogs,
    monthly_rules: rules,
    stats: stats,
    calendar_days: calendarDays,
  };
}

function buildCalendarMonth_(viewDateStr, rules, allTodos, allLogs) {
  const parts = viewDateStr.split("-").map(Number);
  const y = parts[0];
  const m = parts[1];
  const monthPrefix = viewDateStr.slice(0, 7);
  const daysInMonth = new Date(y, m, 0).getDate();

  const todoMap = {};
  const skippedRulesByDate = {};
  allTodos.forEach(function (t) {
    const d = String(t.date || "");
    const st = String(t.status || "");
    if (d.slice(0, 7) === monthPrefix) {
      if (st === "skipped" || st === "archived") {
        if (t.rule_id) {
          if (!skippedRulesByDate[d]) skippedRulesByDate[d] = {};
          skippedRulesByDate[d][String(t.rule_id)] = true;
        }
      } else {
        if (!todoMap[d]) todoMap[d] = { total: 0, done: 0 };
        todoMap[d].total += 1;
        if (st === "done") todoMap[d].done += 1;
      }
    }
  });

  const logMap = {};
  allLogs.forEach(function (l) {
    const d = String(l.date || "");
    if (d.slice(0, 7) === monthPrefix) {
      logMap[d] = (logMap[d] || 0) + 1;
    }
  });

  const out = [];
  for (let d = 1; d <= daysInMonth; d++) {
    const ds = y + "-" + String(m).padStart(2, "0") + "-" + String(d).padStart(2, "0");
    const dueTitles = [];
    const skipMap = skippedRulesByDate[ds] || {};
    rules.forEach(function (r) {
      if (isRuleTriggeredOnDate_(r, ds) && !skipMap[r.id]) dueTitles.push(r.title);
    });
    const td = todoMap[ds] || { total: 0, done: 0 };
    out.push({
      date: ds,
      due_rules: dueTitles,
      todos_total: td.total,
      todos_done: td.done,
      logs_count: logMap[ds] || 0,
    });
  }
  return out;
}

function computeStats_(allLogs, viewDateStr) {
  const countsByDate = {};
  allLogs.forEach(function (l) {
    if (l.date) countsByDate[l.date] = (countsByDate[l.date] || 0) + 1;
  });

  const todayStr = formatDate_(new Date());
  let streak = 0;
  let cursor = countsByDate[todayStr] > 0 ? todayStr : addDays_(todayStr, -1);
  while (countsByDate[cursor] > 0) {
    streak += 1;
    cursor = addDays_(cursor, -1);
  }

  // Current 7-day rolling window ending today
  const weekStart = addDays_(todayStr, -6);
  let weekDone = 0;
  let monthDone = 0;
  const viewMonthPrefix = viewDateStr.slice(0, 7);
  const monthHeatmap = {};

  Object.keys(countsByDate).forEach(function (d) {
    const c = countsByDate[d];
    if (d >= weekStart && d <= todayStr) weekDone += c;
    if (d.slice(0, 7) === viewMonthPrefix) {
      monthDone += c;
      monthHeatmap[d] = c;
    }
  });

  return {
    streak: streak,
    week_done: weekDone,
    month_done: monthDone,
    month_heatmap: monthHeatmap,
  };
}

function addTodo_(dateStr, title) {
  const cleanTitle = String(title || "").trim();
  if (!cleanTitle) throw new Error("Todo title cannot be empty");
  const sheets = ensureSheets_();
  const id = genId_("td");
  const nowIso = new Date().toISOString();
  sheets.Daily_Todos.appendRow([id, dateStr, cleanTitle, "manual", "", "pending", nowIso, "", false]);
  return {
    todo: {
      id: id,
      date: dateStr,
      title: cleanTitle,
      source: "manual",
      rule_id: "",
      status: "pending",
      created_at: nowIso,
      done_at: "",
      pinned: false,
    },
  };
}

function updateTodo_(todoId, title, pinned) {
  const sheets = ensureSheets_();
  const todos = readRows_(sheets.Daily_Todos, SHEET_SCHEMAS.Daily_Todos);
  const target = todos.find(function (t) { return String(t.id) === String(todoId); });
  if (!target) throw new Error("Todo not found: " + todoId);

  if (title !== undefined) {
    const cleanTitle = String(title).trim();
    if (!cleanTitle) throw new Error("Todo title cannot be empty");
    sheets.Daily_Todos.getRange(target._row, 3).setValue(cleanTitle);
  }
  if (pinned !== undefined) {
    sheets.Daily_Todos.getRange(target._row, 9).setValue(toBool_(pinned));
  }
  return { id: String(target.id), updated: true };
}

function toggleTodo_(todoId) {
  const sheets = ensureSheets_();
  const todos = readRows_(sheets.Daily_Todos, SHEET_SCHEMAS.Daily_Todos);
  const target = todos.find(function (t) { return String(t.id) === String(todoId); });
  if (!target) throw new Error("Todo not found: " + todoId);

  const nextStatus = String(target.status) === "done" ? "pending" : "done";
  const nowIso = new Date().toISOString();
  const nextDoneAt = nextStatus === "done" ? nowIso : "";

  sheets.Daily_Todos.getRange(target._row, 6).setValue(nextStatus);
  sheets.Daily_Todos.getRange(target._row, 8).setValue(nextDoneAt);

  const logs = readRows_(sheets.Daily_Logs, SHEET_SCHEMAS.Daily_Logs);
  if (nextStatus === "done") {
    const alreadyLogged = logs.some(function (l) {
      return String(l.todo_id) === String(target.id) && String(l.date) === String(target.date);
    });
    if (!alreadyLogged) {
      const logId = genId_("lg");
      const tag = String(target.source) === "monthly" ? "每月例行" : "待辦完成";
      sheets.Daily_Logs.appendRow([logId, String(target.date), String(target.title), "todo", String(target.id), tag, nowIso]);
    }
  } else {
    // Remove auto-generated completion log if toggled back to pending
    for (let i = logs.length - 1; i >= 0; i--) {
      if (String(logs[i].todo_id) === String(target.id)) {
        sheets.Daily_Logs.deleteRow(logs[i]._row);
      }
    }
  }

  return { id: String(target.id), status: nextStatus, done_at: nextDoneAt };
}

function skipTodo_(todoId) {
  const sheets = ensureSheets_();
  const todos = readRows_(sheets.Daily_Todos, SHEET_SCHEMAS.Daily_Todos);
  const target = todos.find(function (t) { return String(t.id) === String(todoId); });
  if (!target) throw new Error("Todo not found: " + todoId);

  const nextStatus = String(target.status) === "skipped" ? "pending" : "skipped";
  sheets.Daily_Todos.getRange(target._row, 6).setValue(nextStatus);
  sheets.Daily_Todos.getRange(target._row, 8).setValue("");

  if (nextStatus === "skipped") {
    const logs = readRows_(sheets.Daily_Logs, SHEET_SCHEMAS.Daily_Logs);
    for (let i = logs.length - 1; i >= 0; i--) {
      if (String(logs[i].todo_id) === String(target.id)) {
        sheets.Daily_Logs.deleteRow(logs[i]._row);
      }
    }
  }
  return { id: String(target.id), status: nextStatus };
}

function postponeTodo_(todoId, targetDate) {
  const sheets = ensureSheets_();
  const todos = readRows_(sheets.Daily_Todos, SHEET_SCHEMAS.Daily_Todos);
  const target = todos.find(function (t) { return String(t.id) === String(todoId); });
  if (!target) throw new Error("Todo not found: " + todoId);

  const nextDate = targetDate && /^\d{4}-\d{2}-\d{2}$/.test(String(targetDate))
    ? String(targetDate)
    : addDays_(String(target.date), 1);
  sheets.Daily_Todos.getRange(target._row, 2).setValue(nextDate);
  return { id: String(target.id), date: nextDate };
}

function carryOverTodos_(ids, targetDate, mode) {
  const sheets = ensureSheets_();
  const idSet = {};
  (ids || []).forEach(function (id) { idSet[String(id)] = true; });
  const todos = readRows_(sheets.Daily_Todos, SHEET_SCHEMAS.Daily_Todos);
  let updated = 0;

  todos.forEach(function (t) {
    if (idSet[String(t.id)]) {
      if (mode === "archive") {
        sheets.Daily_Todos.getRange(t._row, 6).setValue("archived");
      } else {
        sheets.Daily_Todos.getRange(t._row, 2).setValue(targetDate);
      }
      updated += 1;
    }
  });
  return { updated: updated, mode: mode, target_date: targetDate };
}

function addLog_(dateStr, title, tag) {
  const cleanTitle = String(title || "").trim();
  if (!cleanTitle) throw new Error("Log title cannot be empty");
  const sheets = ensureSheets_();
  const id = genId_("lg");
  const nowIso = new Date().toISOString();
  const cleanTag = String(tag || "").trim();
  sheets.Daily_Logs.appendRow([id, dateStr, cleanTitle, "manual", "", cleanTag, nowIso]);
  return {
    log: {
      id: id,
      date: dateStr,
      title: cleanTitle,
      source: "manual",
      todo_id: "",
      tag: cleanTag,
      created_at: nowIso,
    },
  };
}

function saveMonthlyRule_(body) {
  const sheets = ensureSheets_();
  const day = Math.min(31, Math.max(1, Number(body.day_of_month || 1)));
  const title = String(body.title || "").trim();
  const active = body.active === undefined ? true : toBool_(body.active);
  const ruleType = String(body.rule_type || "monthly");
  const weekdays = String(body.weekdays || "");
  const intervalDays = Math.max(1, Number(body.interval_days || 1));
  const startDate = String(body.start_date || "");
  const endDate = String(body.end_date || "");
  const rules = readRows_(sheets.Monthly_Rules, SHEET_SCHEMAS.Monthly_Rules);

  if (body.id) {
    const existing = rules.find(function (r) { return String(r.id) === String(body.id); });
    if (!existing) throw new Error("Monthly rule not found: " + body.id);
    if (body.day_of_month !== undefined) sheets.Monthly_Rules.getRange(existing._row, 2).setValue(day);
    if (title) sheets.Monthly_Rules.getRange(existing._row, 3).setValue(title);
    if (body.active !== undefined) sheets.Monthly_Rules.getRange(existing._row, 4).setValue(active);
    if (body.rule_type !== undefined) sheets.Monthly_Rules.getRange(existing._row, 6).setValue(ruleType);
    if (body.weekdays !== undefined) sheets.Monthly_Rules.getRange(existing._row, 7).setValue(weekdays);
    if (body.interval_days !== undefined) sheets.Monthly_Rules.getRange(existing._row, 8).setValue(intervalDays);
    if (body.start_date !== undefined) sheets.Monthly_Rules.getRange(existing._row, 9).setValue(startDate);
    if (body.end_date !== undefined) sheets.Monthly_Rules.getRange(existing._row, 10).setValue(endDate);
    return {
      rule: {
        id: String(existing.id),
        day_of_month: body.day_of_month !== undefined ? day : Number(existing.day_of_month),
        title: title || String(existing.title),
        active: body.active !== undefined ? active : toBool_(existing.active),
        rule_type: body.rule_type !== undefined ? ruleType : String(existing.rule_type || "monthly"),
        weekdays: body.weekdays !== undefined ? weekdays : String(existing.weekdays || ""),
        interval_days: body.interval_days !== undefined ? intervalDays : Number(existing.interval_days || 1),
        start_date: body.start_date !== undefined ? startDate : String(existing.start_date || ""),
        end_date: body.end_date !== undefined ? endDate : String(existing.end_date || ""),
      },
    };
  }

  if (!title) throw new Error("Rule title cannot be empty");
  const id = genId_("mr");
  const nowIso = new Date().toISOString();
  sheets.Monthly_Rules.appendRow([id, day, title, active, nowIso, ruleType, weekdays, intervalDays, startDate, endDate]);
  return {
    rule: {
      id: id,
      day_of_month: day,
      title: title,
      active: active,
      created_at: nowIso,
      rule_type: ruleType,
      weekdays: weekdays,
      interval_days: intervalDays,
      start_date: startDate,
      end_date: endDate,
    },
  };
}

function deleteRowById_(sheetName, id) {
  const sheets = ensureSheets_();
  const sh = sheets[sheetName];
  const rows = readRows_(sh, SHEET_SCHEMAS[sheetName]);
  const target = rows.find(function (r) { return String(r.id) === String(id); });
  if (!target) return { deleted: false, id: String(id) };
  sh.deleteRow(target._row);
  return { deleted: true, id: String(id) };
}

function exportAllData_() {
  const sheets = ensureSheets_();
  return {
    exported_at: new Date().toISOString(),
    monthly_rules: readRows_(sheets.Monthly_Rules, SHEET_SCHEMAS.Monthly_Rules),
    daily_todos: readRows_(sheets.Daily_Todos, SHEET_SCHEMAS.Daily_Todos),
    daily_logs: readRows_(sheets.Daily_Logs, SHEET_SCHEMAS.Daily_Logs),
  };
}

/**
 * Time-driven trigger function (e.g., Daily 08:00-09:00).
 * Only sends a concise Gmail reminder when today has pending items or carry-overs.
 */
function sendDailyReminder() {
  const todayStr = formatDate_(new Date());
  const data = getTodayData_(todayStr);
  const pendingToday = data.todos.filter(function (t) { return t.status === "pending"; });
  const carryOver = data.carry_over_todos || [];

  if (pendingToday.length === 0 && carryOver.length === 0) {
    Logger.log("daylog: nothing pending on " + todayStr + ", skipping reminder email.");
    return;
  }

  const lines = [];
  lines.push("📅 daylog 今日待辦提醒 (" + todayStr + ")");
  lines.push("");

  if (pendingToday.length > 0) {
    lines.push("【今日待辦】");
    pendingToday.forEach(function (t, i) {
      const tag = t.source === "monthly" ? "[每月固定] " : "";
      lines.push((i + 1) + ". " + tag + t.title);
    });
    lines.push("");
  }

  if (carryOver.length > 0) {
    lines.push("【昨日／近期未完成（可一鍵帶到今天）】");
    carryOver.forEach(function (t) {
      lines.push("- (" + t.date + ") " + t.title);
    });
    lines.push("");
  }

  const appUrl = PropertiesService.getScriptProperties().getProperty("APP_URL");
  if (appUrl) {
    lines.push("👉 打開網頁直接打勾：" + appUrl);
  }

  const recipient = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail();
  if (recipient) {
    MailApp.sendEmail({
      to: recipient,
      subject: "[daylog] " + todayStr + " 今日有 " + pendingToday.length + " 項待辦" + (carryOver.length ? "（+" + carryOver.length + " 未完）" : ""),
      body: lines.join("\n"),
    });
  }

  // Optional hook if you later add LINE Messaging API Push:
  // sendLinePush_(lines.join("\n"));
}

/*
function sendLinePush_(messageText) {
  const props = PropertiesService.getScriptProperties();
  const channelToken = props.getProperty("LINE_CHANNEL_ACCESS_TOKEN");
  const userId = props.getProperty("LINE_USER_ID");
  if (!channelToken || !userId) return;
  UrlFetchApp.fetch("https://api.line.me/v2/bot/message/push", {
    method: "post",
    contentType: "application/json",
    headers: { Authorization: "Bearer " + channelToken },
    payload: JSON.stringify({ to: userId, messages: [{ type: "text", text: messageText }] }),
  });
}
*/
