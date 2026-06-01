/**
 * Code.gs - GAS Webアプリ エントリポイント
 */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('myu-calender | タスク管理')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getTasks(dateStr) {
  try {
    return { success: true, data: fetchTasksByDate(dateStr) };
  } catch (e) {
    Logger.log('[getTasks] ERROR: ' + e.message + '\n' + e.stack);
    return { success: false, error: e.message };
  }
}

function addTask(task) {
  try {
    var row = insertTask(task.date, task.period, task.taskName, task.estimatedMin);
    return { success: true, rowIndex: row };
  } catch (e) {
    Logger.log('[addTask] ERROR: ' + e.message);
    return { success: false, error: e.message };
  }
}

function updateTask(task) {
  try {
    modifyTask(task.rowIndex, task.actualMin, task.done);
    return { success: true };
  } catch (e) {
    Logger.log('[updateTask] ERROR: ' + e.message);
    return { success: false, error: e.message };
  }
}

function deleteTask(rowIndex) {
  try {
    removeTask(rowIndex);
    return { success: true };
  } catch (e) {
    Logger.log('[deleteTask] ERROR: ' + e.message);
    return { success: false, error: e.message };
  }
}

function getHistoryData(days) {
  try {
    return { success: true, data: fetchHistoryData(days || 14) };
  } catch (e) {
    Logger.log('[getHistoryData] ERROR: ' + e.message);
    return { success: false, error: e.message };
  }
}

function getSpreadsheetUrl() {
  try {
    var ss = getOrCreateSpreadsheet();
    return { success: true, url: ss.getUrl() };
  } catch (e) {
    Logger.log('[getSpreadsheetUrl] ERROR: ' + e.message);
    return { success: false, error: e.message };
  }
}

function swapTaskRows(data) {
  try {
    swapTasks(data.rowIndex1, data.rowIndex2);
    return { success: true };
  } catch (e) {
    Logger.log('[swapTaskRows] ERROR: ' + e.message);
    return { success: false, error: e.message };
  }
}

function updateEstimatedTime(data) {
  try {
    updateEstimated(data.rowIndex, data.estimatedMin);
    return { success: true };
  } catch (e) {
    Logger.log('[updateEstimatedTime] ERROR: ' + e.message);
    return { success: false, error: e.message };
  }
}

function renameTask(data) {
  try {
    updateTaskName(data.rowIndex, data.taskName);
    return { success: true };
  } catch (e) {
    Logger.log('[renameTask] ERROR: ' + e.message);
    return { success: false, error: e.message };
  }
}
