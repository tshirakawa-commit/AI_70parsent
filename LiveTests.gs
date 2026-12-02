/** 実シートで一度だけ実行する貸出テスト。PC-0001に成功貸出を1件残す。 */
function runPcLoanLiveTests() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const devices = ss.getSheetByName('devices');
  const lendings = ss.getSheetByName('lendings');
  const employees = ss.getSheetByName('employees');
  if (!devices || !lendings || !employees) throw new Error('初期データの3シートが必要です。');
  if (lendings.getLastRow() !== 1 || String(devices.getRange(2, 5).getValue()).trim() !== 'AVAILABLE') {
    throw new Error('未使用の初期データではありません。再実行を止めました。');
  }
  const tz = ss.getSpreadsheetTimeZone();
  const base = new Date();
  const dateAfter = days => Utilities.formatDate(new Date(base.getTime() + days * 86400000), tz, 'yyyy/MM/dd');
  const due = dateAfter(1);
  const results = [];
  function check(id, label, operation, expectedOk, expectedText) {
    try {
      const actual = operation();
      const pass = actual.ok === expectedOk && (!expectedText || actual.message.indexOf(expectedText) >= 0);
      results.push({id: id, label: label, pass: pass, actual: actual});
      console.log(id + ' ' + (pass ? 'PASS ' : 'FAIL ') + label + ' => ' + JSON.stringify(actual));
    } catch (error) {
      results.push({id: id, label: label, pass: false, error: String(error)});
      console.log(id + ' FAIL ' + label + ' => ' + String(error));
    }
  }
  check('T01', '必須項目なし', () => lendDevice('PC-0001', 1011, due, '  '), false, '未入力');
  check('T02', '不正日付', () => lendDevice('PC-0001', 1011, '2026/02/30', '検証'), false, '正しい日付');
  check('T03', '31日後', () => lendDevice('PC-0001', 1011, dateAfter(31), '検証'), false, '30日以内');
  check('T04', '社員なし', () => lendDevice('PC-0001', 9999, due, '検証'), false, '社員情報が見つかりません');
  check('T05', '休職社員', () => lendDevice('PC-0001', 1033, due, '検証'), false, '在籍状態');
  check('T06', '端末なし', () => lendDevice('PC-9999', 1011, due, '検証'), false, '端末が見つかりません');
  check('T07', '修理中', () => lendDevice('PC-0004', 1011, due, '検証'), false, '修理中');
  check('T08', '状態と台帳の矛盾', () => lendDevice('PC-0005', 1011, due, '検証'), false, '管理情報');
  check('T09', '利用目的101文字', () => lendDevice('PC-0001', 1011, due, 'あ'.repeat(101)), false, '100文字以内');
  check('T10', '正常貸出と2シート更新', () => {
    const before = lendings.getLastRow();
    const result = lendDevice('PC-0001', 1011, due, '検証');
    const updated = lendings.getLastRow() === before + 1 &&
      String(devices.getRange(2, 5).getValue()).trim() === 'LENT' &&
      Number(lendings.getRange(before + 1, 2).getValue()) === 1;
    if (!updated) throw new Error('2シートの更新結果が一致しません。');
    return result;
  }, true, '貸し出しました');
  check('T11', '同じ申請の再実行', () => lendDevice('PC-0001', 1011, due, '検証'), false, 'すでに貸出中の端末');
  check('T12', '別社員による同じ端末の申請', () => lendDevice('PC-0001', 1024, due, '検証'), false, 'すでに貸出中');
  check('T13', '1人1台の上限', () => lendDevice('PC-0002', 1011, due, '検証'), false, 'すでに貸出中の端末');
  const passed = results.filter(row => row.pass).length;
  console.log('RESULT ' + passed + '/' + results.length + ' PASS');
  return {passed: passed, total: results.length, results: results};
}
