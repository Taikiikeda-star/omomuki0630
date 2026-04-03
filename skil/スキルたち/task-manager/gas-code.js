// ============================================
// 個人タスク管理 - GAS Web App API
// ============================================
// このコードをGoogle Apps Scriptに貼り付けて
// Web Appとしてデプロイしてください
// ============================================

const SPREADSHEET_ID = '1REP7HQf7_tl6xdcjAuprupU_1QuU3H-5QcrkavziAxE';

// --- シート名定数 ---
const SHEET_TASKS = 'タスク管理表';
const SHEET_GOALS = '目標';
const SHEET_INPUTS = 'インプット表';

// --- タスク管理表の列インデックス (0始まり) ---
const COL = {
  PRIORITY: 0,    // A: 優先順位
  ITEM: 1,        // B: 項目
  EST_TIME: 2,    // C: 想定時間（分）
  LINKED_TO: 3,   // D: 繋がる先
  STATUS: 4,      // E: ステータス
  URGENCY: 5,     // F: 緊急度
  IMPORTANCE: 6,  // G: 重要度
  START_DATE: 7,  // H: 着手日
  END_DATE: 8,    // I: 完了日
  NOTES: 9,       // J: 備考
};

// ============================================
// Web App エントリポイント
// ============================================

function doGet(e) {
  try {
    const action = e.parameter.action || '';
    let result;

    switch (action) {
      case 'getTasks':
        result = getTasks(e.parameter);
        break;
      case 'getGoals':
        result = getGoals();
        break;
      case 'getInputs':
        result = getInputs();
        break;
      case 'getSummary':
        result = getTaskSummary();
        break;
      case 'addTask':
        result = addTask(e.parameter);
        break;
      case 'updateTask':
        result = updateTask(e.parameter);
        break;
      case 'deleteTask':
        result = deleteTask(e.parameter);
        break;
      case 'addSubtasks':
        var subtaskItems = e.parameter.subtaskItems ? e.parameter.subtaskItems.split('|') : [];
        var subtaskMinutes = e.parameter.subtaskMinutes ? e.parameter.subtaskMinutes.split('|') : [];
        var subtasks = subtaskItems.map(function(item, i) {
          return {
            item: item,
            estimatedMinutes: subtaskMinutes[i] || '',
          };
        });
        result = addSubtasks({
          subtasks: subtasks,
          parentItem: e.parameter.parentItem || '',
          linkedTo: e.parameter.linkedTo || '',
          urgency: e.parameter.urgency || '',
          importance: e.parameter.importance || '',
        });
        break;
      default:
        result = { error: '不明なアクション: ' + action };
    }

    return jsonResponse(result);
  } catch (err) {
    return jsonResponse({ error: err.message });
  }
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const action = data.action || '';
    let result;

    switch (action) {
      case 'addTask':
        result = addTask(data);
        break;
      case 'updateTask':
        result = updateTask(data);
        break;
      case 'deleteTask':
        result = deleteTask(data);
        break;
      case 'addSubtasks':
        result = addSubtasks(data);
        break;
      default:
        result = { error: '不明なアクション: ' + action };
    }

    return jsonResponse(result);
  } catch (err) {
    return jsonResponse({ error: err.message });
  }
}

// ============================================
// レスポンスヘルパー
// ============================================

function jsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ============================================
// GET: タスク一覧取得
// ============================================

function getTasks(params) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_TASKS);
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return { tasks: [], message: 'タスクがありません' };
  }

  const range = sheet.getRange(2, 1, lastRow - 1, 10);
  const values = range.getValues();
  const tasks = [];

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    // 項目名が空ならスキップ
    if (!row[COL.ITEM] || String(row[COL.ITEM]).trim() === '') continue;

    const task = {
      rowIndex: i + 2, // シート上の実際の行番号
      priority: row[COL.PRIORITY] || '',
      item: row[COL.ITEM] || '',
      estimatedMinutes: row[COL.EST_TIME] || '',
      linkedTo: row[COL.LINKED_TO] || '',
      status: row[COL.STATUS] || '',
      urgency: row[COL.URGENCY] || '',
      importance: row[COL.IMPORTANCE] || '',
      startDate: formatDate(row[COL.START_DATE]),
      endDate: formatDate(row[COL.END_DATE]),
      notes: row[COL.NOTES] || '',
    };

    // フィルタリング
    if (params) {
      if (params.status && task.status !== params.status) continue;
      if (params.urgency && task.urgency !== params.urgency) continue;
      if (params.linkedTo && task.linkedTo !== params.linkedTo) continue;
      if (params.importance && task.importance !== params.importance) continue;
    }

    tasks.push(task);
  }

  return { tasks: tasks, count: tasks.length };
}

// ============================================
// GET: 目標取得
// ============================================

function getGoals() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_GOALS);
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return { goals: [], message: '目標がありません' };
  }

  const range = sheet.getRange(1, 1, lastRow, 6);
  const values = range.getValues();

  const qualitative = [];
  const quantitative = [];
  const skills = [];
  let section = 'goals'; // goals or skills

  for (let i = 1; i < values.length; i++) {
    const row = values[i];

    // スキルセクション検出（行11: タス/引く/磨く）
    if (String(row[0]).includes('タス') || String(row[2]).includes('磨く')) {
      section = 'skills';
      continue;
    }

    if (section === 'goals') {
      if (row[0] && String(row[0]).trim() !== '') {
        qualitative.push({
          goal: String(row[0]),
          deadline: formatDate(row[1]),
        });
      }
      if (row[2] && String(row[2]).trim() !== '') {
        quantitative.push({
          goal: String(row[2]),
          deadline: formatDate(row[3]),
        });
      }
    } else if (section === 'skills') {
      if (row[0] && String(row[0]).trim() !== '') {
        skills.push({
          task: String(row[0]),
          pull: String(row[2] || ''),
          polish: String(row[4] || ''),
        });
      }
    }
  }

  return {
    qualitativeGoals: qualitative,
    quantitativeGoals: quantitative,
    skills: skills,
  };
}

// ============================================
// GET: インプット表取得
// ============================================

function getInputs() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_INPUTS);
  const lastRow = sheet.getLastRow();

  if (lastRow < 3) {
    return { inputs: [], message: 'インプットがありません' };
  }

  const range = sheet.getRange(3, 2, lastRow - 2, 5);
  const values = range.getValues();
  const inputs = [];

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    if (!row[0] && !row[1] && !row[2]) continue;

    inputs.push({
      date: formatDate(row[0]),
      example: String(row[1] || ''),
      action: String(row[2] || ''),
      output: String(row[3] || ''),
      background: String(row[4] || ''),
    });
  }

  return { inputs: inputs, count: inputs.length };
}

// ============================================
// GET: タスクサマリー（進捗概要）
// ============================================

function getTaskSummary() {
  const result = getTasks({});
  const tasks = result.tasks;

  const summary = {
    total: tasks.length,
    byStatus: {},
    byUrgency: {},
    byLinkedTo: {},
    overdue: [],
    inProgress: [],
    notStarted: [],
  };

  const today = new Date();
  today.setHours(0, 0, 0, 0);

  tasks.forEach(function(task) {
    // ステータス別集計
    const status = task.status || '未設定';
    summary.byStatus[status] = (summary.byStatus[status] || 0) + 1;

    // 緊急度別集計
    const urgency = task.urgency || '未設定';
    summary.byUrgency[urgency] = (summary.byUrgency[urgency] || 0) + 1;

    // 繋がる先別集計
    const linked = task.linkedTo || '未設定';
    summary.byLinkedTo[linked] = (summary.byLinkedTo[linked] || 0) + 1;

    // ステータス別分類
    if (task.status === '取り組み中') {
      summary.inProgress.push(task);
    } else if (task.status === '未着手') {
      summary.notStarted.push(task);
    }
  });

  return summary;
}

// ============================================
// POST: タスク追加
// ============================================

function addTask(data) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_TASKS);
  const lastRow = sheet.getLastRow();

  // 空の行を探す（項目列が空の最初の行）
  let targetRow = lastRow + 1;
  if (lastRow >= 2) {
    const items = sheet.getRange(2, COL.ITEM + 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < items.length; i++) {
      if (!items[i][0] || String(items[i][0]).trim() === '') {
        targetRow = i + 2;
        break;
      }
    }
  }

  const rowData = [
    data.priority || '',
    data.item || '',
    data.estimatedMinutes || '',
    data.linkedTo || '',
    data.status || '未着手',
    data.urgency || '普通',
    data.importance || '普通',
    data.startDate ? new Date(data.startDate) : '',
    '',  // 完了日は空
    data.notes || '',
  ];

  sheet.getRange(targetRow, 1, 1, 10).setValues([rowData]);

  return {
    success: true,
    message: 'タスクを追加しました: ' + data.item,
    rowIndex: targetRow,
  };
}

// ============================================
// POST: タスク更新
// ============================================

function updateTask(data) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_TASKS);

  // rowIndex または item名で検索
  let targetRow = data.rowIndex;

  if (!targetRow && data.item) {
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const items = sheet.getRange(2, COL.ITEM + 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < items.length; i++) {
        if (String(items[i][0]).trim() === String(data.item).trim()) {
          targetRow = i + 2;
          break;
        }
      }
    }
  }

  if (!targetRow) {
    return { success: false, error: 'タスクが見つかりません: ' + (data.item || '') };
  }

  // 更新するフィールドのみ書き込み
  const fields = {
    priority: COL.PRIORITY,
    item: COL.ITEM,
    estimatedMinutes: COL.EST_TIME,
    linkedTo: COL.LINKED_TO,
    status: COL.STATUS,
    urgency: COL.URGENCY,
    importance: COL.IMPORTANCE,
    startDate: COL.START_DATE,
    endDate: COL.END_DATE,
    notes: COL.NOTES,
  };

  let updatedFields = [];

  for (const key in fields) {
    if (data[key] !== undefined && key !== 'item') {
      let value = data[key];
      if ((key === 'startDate' || key === 'endDate') && value) {
        value = new Date(value);
      }
      sheet.getRange(targetRow, fields[key] + 1).setValue(value);
      updatedFields.push(key);
    }
  }

  // ステータスが「完了」に変更された場合、完了日を自動設定
  if (data.status === '完了' && !data.endDate) {
    sheet.getRange(targetRow, COL.END_DATE + 1).setValue(new Date());
    updatedFields.push('endDate(自動)');
  }

  return {
    success: true,
    message: 'タスクを更新しました',
    rowIndex: targetRow,
    updatedFields: updatedFields,
  };
}

// ============================================
// POST: タスク削除
// ============================================

function deleteTask(data) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_TASKS);

  let targetRow = data.rowIndex;

  if (!targetRow && data.item) {
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const items = sheet.getRange(2, COL.ITEM + 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < items.length; i++) {
        if (String(items[i][0]).trim() === String(data.item).trim()) {
          targetRow = i + 2;
          break;
        }
      }
    }
  }

  if (!targetRow) {
    return { success: false, error: 'タスクが見つかりません' };
  }

  // 行の内容をクリア（行自体は削除しない、ドロップダウンを保持）
  sheet.getRange(targetRow, 1, 1, 10).clearContent();

  return {
    success: true,
    message: 'タスクを削除しました',
    rowIndex: targetRow,
  };
}

// ============================================
// POST: サブタスク一括追加
// ============================================

function addSubtasks(data) {
  if (!data.subtasks || !Array.isArray(data.subtasks)) {
    return { success: false, error: 'subtasks配列が必要です' };
  }

  const results = [];
  const parentItem = data.parentItem || '';

  data.subtasks.forEach(function(subtask) {
    const taskData = {
      priority: subtask.priority || '',
      item: subtask.item,
      estimatedMinutes: subtask.estimatedMinutes || '',
      linkedTo: subtask.linkedTo || data.linkedTo || '',
      status: '未着手',
      urgency: subtask.urgency || data.urgency || '普通',
      importance: subtask.importance || data.importance || '普通',
      notes: parentItem ? '親タスク: ' + parentItem : (subtask.notes || ''),
    };

    const result = addTask(taskData);
    results.push(result);
  });

  return {
    success: true,
    message: results.length + '件のサブタスクを追加しました',
    parentItem: parentItem,
    results: results,
  };
}

// ============================================
// ユーティリティ
// ============================================

function formatDate(value) {
  if (!value) return '';
  if (value instanceof Date) {
    if (isNaN(value.getTime())) return '';
    const y = value.getFullYear();
    const m = String(value.getMonth() + 1).padStart(2, '0');
    const d = String(value.getDate()).padStart(2, '0');
    return y + '/' + m + '/' + d;
  }
  return String(value);
}

// ============================================
// テスト用（GASエディタから直接実行）
// ============================================

function testGetTasks() {
  const result = getTasks({});
  Logger.log(JSON.stringify(result, null, 2));
}

function testGetGoals() {
  const result = getGoals();
  Logger.log(JSON.stringify(result, null, 2));
}

function testGetSummary() {
  const result = getTaskSummary();
  Logger.log(JSON.stringify(result, null, 2));
}
