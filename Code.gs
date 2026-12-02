/** @OnlyCurrentDoc */
/** PC貸出処理。スプレッドシートのタイムゾーンを業務日付の基準とする。 */
const LOAN_HEADERS_ = {
  devices: ['id', 'asset_no', 'model_name', 'device_type', 'status', 'purchased_at'],
  lendings: ['id', 'device_id', 'user_id', 'lent_at', 'due_date', 'returned_at', 'purpose'],
  employees: ['id', 'name', 'department', 'employment_status']
};

const LOAN_MESSAGES_ = {
  required: '未入力の必須項目があります。すべて入力してください。',
  userFormat: '社員IDの形式が正しくありません。',
  purposeLength: '利用目的は100文字以内で入力してください。',
  dateFormat: '返却予定日を正しい日付で入力してください。',
  datePast: '返却予定日には本日以降の日付を指定してください。',
  dateFuture: '返却予定日は30日以内にしてください。',
  busy: '現在、貸出処理が混み合っています。少し待ってから再度お試しください。',
  employeeMissing: '社員情報が見つかりません。社員IDを確認してください。',
  inactive: '現在の在籍状態では端末を借りることができません。',
  overdue: '返却予定日を過ぎた端末があります。先に返却してください。',
  userHasLoan: 'すでに貸出中の端末があります。返却後に申請してください。',
  deviceMissing: '指定された端末が見つかりません。選択し直してください。',
  inconsistent: '端末の管理情報を確認できないため貸出できません。管理者に連絡してください。',
  lent: '選択された端末はすでに貸出中です。別の端末を選択してください。',
  unavailable: 'この端末は修理中または廃棄済みのため貸出できません。',
  failed: '貸出処理を完了できませんでした。貸出状況を確認し、解決しない場合は管理者へ連絡してください。'
};

/**
 * @param {string} assetNo 資産番号
 * @param {number|string} userId 社員ID
 * @param {string} dueDate YYYY/MM/DD
 * @param {string} purpose 利用目的
 * @return {{ok:boolean,message:string}}
 */
function lendDevice(assetNo, userId, dueDate, purpose) {
  const input = validateLoanInput_(assetNo, userId, dueDate, purpose);
  if (input.error) return loanFailure_(input.error);

  let lock;
  try {
    lock = LockService.getScriptLock();
    if (!lock.tryLock(20000)) return loanFailure_(LOAN_MESSAGES_.busy);
  } catch (error) {
    recordLoanIncident_('LOCK_ERROR', {error: String(error)});
    return loanFailure_(LOAN_MESSAGES_.busy);
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) throw new Error('Active spreadsheet is unavailable');
    const tz = ss.getSpreadsheetTimeZone();
    const sheets = loanSheets_(ss);
    const today = parseLoanDate_(Utilities.formatDate(new Date(), tz, 'yyyy/MM/dd'));
    const days = Math.round((input.due.epoch - today.epoch) / 86400000);
    if (days < 0) return loanFailure_(LOAN_MESSAGES_.datePast);
    if (days > 30) return loanFailure_(LOAN_MESSAGES_.dateFuture);

    const employees = loanRows_(sheets.employees);
    const employee = employees.find(row => Number(row[0]) === input.userId);
    if (!employee) return loanFailure_(LOAN_MESSAGES_.employeeMissing);
    if (String(employee[3]).trim() !== 'ACTIVE') return loanFailure_(LOAN_MESSAGES_.inactive);

    const lendings = loanRows_(sheets.lendings);
    const active = lendings.filter(row => loanBlank_(row[5]));
    const userLoans = active.filter(row => Number(row[2]) === input.userId);
    if (userLoans.some(row => {
      const due = loanSheetDate_(row[4], tz);
      return due && due.epoch < today.epoch;
    })) return loanFailure_(LOAN_MESSAGES_.overdue);
    if (userLoans.length) return loanFailure_(LOAN_MESSAGES_.userHasLoan);

    const devices = loanRows_(sheets.devices);
    const matches = devices.filter(row => String(row[1]).trim() === input.assetNo);
    if (!matches.length) return loanFailure_(LOAN_MESSAGES_.deviceMissing);
    if (matches.length !== 1) return loanFailure_(LOAN_MESSAGES_.inconsistent);
    const device = matches[0];
    const deviceId = Number(device[0]);
    if (!Number.isSafeInteger(deviceId) || deviceId <= 0) return loanFailure_(LOAN_MESSAGES_.inconsistent);
    const deviceLoans = active.filter(row => Number(row[1]) === deviceId);
    const status = String(device[4]).trim();
    const expected = status === 'LENT' ? 1 : 0;
    if (!['AVAILABLE', 'LENT', 'REPAIR', 'DISPOSED'].includes(status) || deviceLoans.length !== expected) {
      return loanFailure_(LOAN_MESSAGES_.inconsistent);
    }
    if (status === 'LENT') return loanFailure_(LOAN_MESSAGES_.lent);
    if (status !== 'AVAILABLE') return loanFailure_(LOAN_MESSAGES_.unavailable);

    // 全処理が同じ ScriptLock を使うことを前提に、IDと行を確保する。
    const nextId = nextLoanId_(lendings);
    const lendingRow = sheets.lendings.getLastRow() + 1;
    const deviceRow = devices.indexOf(device) + 2;
    const dueForSheet = Utilities.parseDate(input.due.text, tz, 'yyyy/MM/dd');
    const loan = [nextId, deviceId, input.userId, new Date(), dueForSheet, '', input.purpose];
    return commitLoan_(sheets, deviceRow, lendingRow, loan, input.assetNo, input.due.text);
  } catch (error) {
    recordLoanIncident_('UNEXPECTED_ERROR', {error: String(error)});
    return loanFailure_(LOAN_MESSAGES_.failed);
  } finally {
    lock.releaseLock();
  }
}

function validateLoanInput_(assetNo, userId, dueDate, purpose) {
  const asset = typeof assetNo === 'string' ? assetNo.trim() : '';
  const user = typeof userId === 'number' || typeof userId === 'string' ? String(userId).trim() : '';
  const dateText = typeof dueDate === 'string' ? dueDate.trim() : '';
  const purposeText = typeof purpose === 'string' ? purpose.trim() : '';
  if (!asset || !user || !dateText || !purposeText) return {error: LOAN_MESSAGES_.required};
  if (!/^[1-9]\d*$/.test(user) || !Number.isSafeInteger(Number(user))) return {error: LOAN_MESSAGES_.userFormat};
  if (Array.from(purposeText).length > 100) return {error: LOAN_MESSAGES_.purposeLength};
  const due = parseLoanDate_(dateText);
  if (!due) return {error: LOAN_MESSAGES_.dateFormat};
  return {assetNo: asset, userId: Number(user), purpose: purposeText, due: due};
}

function parseLoanDate_(text) {
  const match = /^(\d{4})\/(\d{2})\/(\d{2})$/.exec(text);
  if (!match) return null;
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const date = new Date(Date.UTC(year, month - 1, day));
  if (date.getUTCFullYear() !== year || date.getUTCMonth() + 1 !== month || date.getUTCDate() !== day) return null;
  return {text: text, date: date, epoch: date.getTime()};
}

function loanSheetDate_(value, tz) {
  if (value instanceof Date && !isNaN(value.getTime())) return parseLoanDate_(Utilities.formatDate(value, tz, 'yyyy/MM/dd'));
  if (typeof value === 'string') return parseLoanDate_(value.trim());
  return null;
}

function loanBlank_(value) {
  return value === null || value === '' || (typeof value === 'string' && value.trim() === '');
}

function loanSheets_(ss) {
  const result = {};
  for (const name of Object.keys(LOAN_HEADERS_)) {
    const sheet = ss.getSheetByName(name);
    if (!sheet) throw new Error('Missing sheet: ' + name);
    const actual = sheet.getRange(1, 1, 1, LOAN_HEADERS_[name].length).getValues()[0];
    if (actual.some((value, index) => String(value).trim() !== LOAN_HEADERS_[name][index])) {
      throw new Error('Unexpected headers: ' + name);
    }
    result[name] = sheet;
  }
  return result;
}

function loanRows_(sheet) {
  const count = sheet.getLastRow() - 1;
  if (count <= 0) return [];
  // 行番号を保つため空行も含める。既存台帳の空行はID検証で検出する。
  return sheet.getRange(2, 1, count, sheet.getLastColumn()).getValues();
}

function nextLoanId_(rows) {
  let max = 0;
  for (const row of rows) {
    if (row.every(loanBlank_)) continue;
    const id = Number(row[0]);
    if (!Number.isSafeInteger(id) || id <= 0) throw new Error('Lending ID must be a positive integer');
    max = Math.max(max, id);
  }
  return max + 1;
}

function commitLoan_(sheets, deviceRow, lendingRow, loan, assetNo, dueText) {
  let error = null;
  try {
    sheets.lendings.getRange(lendingRow, 1, 1, loan.length).setValues([loan]);
    sheets.devices.getRange(deviceRow, 5).setValue('LENT');
    SpreadsheetApp.flush();
    if (loanCommitComplete_(sheets, deviceRow, loan[0])) {
      return {ok: true, message: assetNo + ' を貸し出しました。返却予定日は ' + dueText + ' です。'};
    }
    error = new Error('Post-write verification failed');
  } catch (caught) {
    error = caught;
  }

  // 書き込みは成功して応答だけ失敗した可能性がある。まず実データを再確認する。
  try {
    if (loanCommitComplete_(sheets, deviceRow, loan[0])) {
      return {ok: true, message: assetNo + ' を貸し出しました。返却予定日は ' + dueText + ' です。'};
    }
  } catch (ignored) {}

  let restored = false;
  try {
    const found = findLoanRowById_(sheets.lendings, loan[0]);
    if (found) {
      if (Number(found.values[1]) !== loan[1] || Number(found.values[2]) !== loan[2]) {
        throw new Error('New lending row no longer matches');
      }
      sheets.lendings.getRange(found.row, 1, 1, loan.length).clearContent();
    }
    SpreadsheetApp.flush();
    if (findLoanRowById_(sheets.lendings, loan[0])) throw new Error('Rollback of lending failed');
    // 台帳の取消を確認してから端末をAVAILABLEに戻す。
    sheets.devices.getRange(deviceRow, 5).setValue('AVAILABLE');
    SpreadsheetApp.flush();
    restored = String(sheets.devices.getRange(deviceRow, 5).getValue()).trim() === 'AVAILABLE';
  } catch (rollbackError) {
    error = new Error(String(error) + '; rollback: ' + String(rollbackError));
  }
  recordLoanIncident_(restored ? 'ROLLED_BACK' : 'MANUAL_REVIEW_REQUIRED', {
    lendingId: loan[0], deviceId: loan[1], userId: loan[2], error: String(error)
  });
  return loanFailure_(LOAN_MESSAGES_.failed);
}

function loanCommitComplete_(sheets, deviceRow, lendingId) {
  const row = findLoanRowById_(sheets.lendings, lendingId);
  return !!row && loanBlank_(row.values[5]) &&
    String(sheets.devices.getRange(deviceRow, 5).getValue()).trim() === 'LENT';
}

function findLoanRowById_(sheet, lendingId) {
  const last = sheet.getLastRow();
  if (last < 2) return null;
  const rows = sheet.getRange(2, 1, last - 1, LOAN_HEADERS_.lendings.length).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (Number(rows[i][0]) === lendingId) return {row: i + 2, values: rows[i]};
  }
  return null;
}

function recordLoanIncident_(type, details) {
  const data = JSON.stringify({type: type, at: new Date().toISOString(), details: details});
  console.error(data);
  try {
    const key = 'PC_LOAN_INCIDENT_' + new Date().getTime() + '_' + Math.floor(Math.random() * 100000);
    PropertiesService.getScriptProperties().setProperty(key, data);
  } catch (ignored) {
    // Script Properties が使えない場合も実行ログには残す。
  }
}

function loanFailure_(message) {
  return {ok: false, message: message};
}
