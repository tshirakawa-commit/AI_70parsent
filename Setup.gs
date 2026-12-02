/**
 * 研修用の空スプレッドシートに、仕様書の3シートと初期データを作成する。
 * 既存データを消さないため、どれか1シートでもデータ行があれば中断する。
 */
function setupPcLoanTrainingSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('スプレッドシートに紐づけたGASから実行してください。');
  const names = ['devices', 'lendings', 'employees'];
  for (const name of names) {
    const sheet = ss.getSheetByName(name);
    if (sheet && sheet.getLastRow() > 1) throw new Error(name + ' に既存データがあります。初期化しません。');
  }
  if (!ss.getSheetByName('devices')) {
    const blank = ss.getSheets().find(sheet => sheet.getName() === 'シート1' && sheet.getLastRow() === 0);
    if (blank) blank.setName('devices');
  }
  const sheets = {};
  for (const name of names) sheets[name] = ss.getSheetByName(name) || ss.insertSheet(name);
  for (const name of names) {
    sheets[name].getRange(1, 1, 1, LOAN_HEADERS_[name].length).setValues([LOAN_HEADERS_[name]]);
    sheets[name].setFrozenRows(1);
  }

  const rawDevices = [
    ['PC-0001','ノートA','AVAILABLE','2021/04/01'],
    ['PC-0002','ノートA','AVAILABLE','2021/04/01'],
    ['PC-0003','ノートA','LENT','2021/04/01'],
    ['PC-0004','ノートA','REPAIR','2021/04/01'],
    ['PC-0005','ノートB','LENT','2022/03/15'],
    ['PC-0006','ノートB','AVAILABLE','2022/03/15'],
    ['PC-0007','ノートB','LENT','2022/03/15'],
    ['PC-0008','ノートB','AVAILABLE','2022/03/15'],
    ['PC-0009','ノートB','LENT','2022/03/15'],
    ['PC-0010','ノートC','DISPOSED','2019/09/01'],
    ['PC-0011','ノートC','AVAILABLE','2023/06/20'],
    ['PC-0012','ノートC','LENT','2023/06/20'],
    ['PC-0013','ノートC','AVAILABLE','2023/06/20'],
    ['PC-0014','ノートC','LENT','2023/06/20'],
    ['PC-0015','ノートD','LENT','2024/08/05'],
    ['PC-0016','ノートD','AVAILABLE','2024/08/05'],
    ['PC-0017','ノートD','AVAILABLE','2024/08/05'],
    ['PC-0018','ノートD','LENT','2024/08/05'],
    ['PC-0019','ノートD','AVAILABLE','2024/08/05'],
    ['PC-0020','ノートD','AVAILABLE','2024/08/05']
  ];
  const tz = ss.getSpreadsheetTimeZone();
  const devices = rawDevices.map((row, index) => [
    index + 1, row[0], row[1], 'LAPTOP', row[2], Utilities.parseDate(row[3], tz, 'yyyy/MM/dd')
  ]);
  sheets.devices.getRange(2, 1, devices.length, LOAN_HEADERS_.devices.length).setValues(devices);

  const employees = [
    [1011, '相沢', '開発部', 'ACTIVE'],
    [1024, '井上', '開発部', 'ACTIVE'],
    [1033, '上田', '営業部', 'LEAVE'],
    [1042, '遠藤', '営業部', 'RETIRED'],
    [1055, '大川', '管理部', 'ACTIVE']
  ];
  sheets.employees.getRange(2, 1, employees.length, LOAN_HEADERS_.employees.length).setValues(employees);
  sheets.devices.getRange(2, 6, devices.length, 1).setNumberFormat('yyyy/mm/dd');
  sheets.lendings.getRange(2, 4, 1, 1).setNumberFormat('yyyy/mm/dd hh:mm:ss');
  sheets.lendings.getRange(2, 5, 1, 1).setNumberFormat('yyyy/mm/dd');
  SpreadsheetApp.flush();
  return '3シート、端末20台、社員5名を作成しました。';
}
