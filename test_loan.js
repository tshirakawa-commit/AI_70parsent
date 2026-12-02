const fs = require('fs');
const vm = require('vm');
const assert = require('assert');
const path = require('path');

const source = fs.readFileSync(path.join(__dirname, 'Code.gs'), 'utf8');
const headers = {
  devices: ['id','asset_no','model_name','device_type','status','purchased_at'],
  lendings: ['id','device_id','user_id','lent_at','due_date','returned_at','purpose'],
  employees: ['id','name','department','employment_status']
};

class FixedDate extends Date {
  constructor(...args) { super(...(args.length ? args : ['2026-04-10T10:00:00Z'])); }
}

function environment(options = {}) {
  class Range {
    constructor(sheet, r, c, nr, nc) { Object.assign(this, {sheet,r,c,nr,nc}); }
    getValues() {
      return Array.from({length:this.nr}, (_, i) => Array.from({length:this.nc}, (_, j) => this.sheet.rows[this.r-1+i]?.[this.c-1+j] ?? ''));
    }
    getValue() { return this.getValues()[0][0]; }
    setValues(values) {
      for (let i=0;i<this.nr;i++) for (let j=0;j<this.nc;j++) this.write(i,j,values[i][j]);
      return this;
    }
    setValue(value) { this.write(0,0,value); return this; }
    write(i,j,value) {
      if (this.sheet.name === 'devices' && this.c+j === 5 && value === 'LENT' && options.failStatusOnce) {
        options.failStatusOnce = false;
        throw new Error('forced status write failure');
      }
      const row = this.r-1+i;
      while (this.sheet.rows.length <= row) this.sheet.rows.push([]);
      this.sheet.rows[row][this.c-1+j] = value;
    }
    clearContent() {
      if (this.sheet.name === 'lendings' && options.failClearOnce) {
        options.failClearOnce = false;
        throw new Error('forced rollback failure');
      }
      for (let i=0;i<this.nr;i++) for (let j=0;j<this.nc;j++) this.write(i,j,'');
      return this;
    }
  }
  class Sheet {
    constructor(name, rows) { this.name=name; this.rows=rows.map(r=>r.slice()); }
    getLastRow() {
      for (let i=this.rows.length-1;i>=0;i--) if (this.rows[i].some(v=>v!=='' && v!==null && v!==undefined)) return i+1;
      return 0;
    }
    getLastColumn() { return this.rows[0].length; }
    getRange(r,c,nr=1,nc=1) { return new Range(this,r,c,nr,nc); }
  }
  const sheets = {
    devices: new Sheet('devices', [headers.devices,
      [1,'PC-0001','ノートA','LAPTOP','AVAILABLE',''],
      [2,'PC-0002','ノートA','LAPTOP','AVAILABLE',''],
      [3,'PC-0003','ノートA','LAPTOP','LENT',''],
      [4,'PC-0004','ノートA','LAPTOP','REPAIR',''],
      [5,'PC-0005','ノートB','LAPTOP','LENT','']]),
    lendings: new Sheet('lendings', [headers.lendings]),
    employees: new Sheet('employees', [headers.employees,
      [1011,'相沢','開発部','ACTIVE'],[1024,'井上','開発部','ACTIVE'],
      [1033,'上田','営業部','LEAVE'],[1042,'遠藤','営業部','RETIRED']])
  };
  let locked = false;
  const context = vm.createContext({
    Date: FixedDate,
    console: {error() {}},
    Math,
    LockService: {getScriptLock: () => ({
      tryLock: () => { if (options.lockUnavailable || locked) return false; locked=true; return true; },
      releaseLock: () => { locked=false; }
    })},
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({getSpreadsheetTimeZone:()=> 'Asia/Tokyo', getSheetByName:name=>sheets[name]}),
      flush: () => {}
    },
    Utilities: {
      formatDate: date => {
        const utc = date.toISOString().slice(0,10);
        return utc.replace(/-/g,'/');
      },
      parseDate: text => new FixedDate(text.replace(/\//g,'-')+'T00:00:00Z')
    },
    PropertiesService: {getScriptProperties:()=>({setProperty(){}})}
  });
  vm.runInContext(source, context);
  return {lend: (...args)=>context.lendDevice(...args), sheets};
}

const tests = [];
function test(name, fn) { tests.push({name, fn}); }
const due = '2026/04/20';

test('正常貸出: 台帳と端末状態を両方更新', () => {
  const e=environment(); const r=e.lend('PC-0001',1011,due,'検証');
  assert.equal(r.ok,true); assert.equal(e.sheets.devices.rows[1][4],'LENT');
  assert.equal(e.sheets.lendings.rows[1][1],1);
});
test('連打相当: 同一社員の再実行を拒否', () => {
  const e=environment(); assert.equal(e.lend('PC-0001',1011,due,'検証').ok,true);
  assert.equal(e.lend('PC-0001',1011,due,'検証').ok,false);
  assert.equal(e.sheets.lendings.getLastRow(),2);
});
test('別社員による同一端末への追加貸出を拒否', () => {
  const e=environment(); e.lend('PC-0001',1011,due,'検証');
  const r=e.lend('PC-0001',1024,due,'出張');
  assert.equal(r.ok,false); assert.match(r.message,/すでに貸出中/);
});
test('存在しない資産番号を拒否', () => {
  const e=environment(); assert.match(e.lend('PC-9999',1011,due,'検証').message,/見つかりません/);
});
test('休職中の社員を拒否', () => {
  const e=environment(); assert.match(e.lend('PC-0001',1033,due,'検証').message,/在籍状態/);
});
test('存在しない日付を拒否', () => {
  const e=environment(); assert.match(e.lend('PC-0001',1011,'2026/02/30','検証').message,/正しい日付/);
});
test('返却予定日は30日後まで許可', () => {
  const e=environment(); assert.equal(e.lend('PC-0001',1011,'2026/05/10','検証').ok,true);
});
test('31日後の返却予定日を拒否', () => {
  const e=environment(); assert.match(e.lend('PC-0001',1011,'2026/05/11','検証').message,/30日以内/);
});
test('マスタLENTと台帳0件の矛盾を拒否', () => {
  const e=environment(); assert.match(e.lend('PC-0005',1011,due,'検証').message,/管理情報/);
});
test('マスタAVAILABLEと台帳未返却1件の矛盾を拒否', () => {
  const e=environment(); e.sheets.lendings.rows.push([1,2,1024,'2026/04/01','2026/04/20','','検証']);
  assert.match(e.lend('PC-0002',1011,due,'検証').message,/管理情報/);
});
test('延滞中の社員を拒否', () => {
  const e=environment(); e.sheets.lendings.rows.push([1,3,1011,'2026/03/01','2026/04/09','','検証']);
  assert.match(e.lend('PC-0001',1011,due,'検証').message,/返却予定日を過ぎた/);
});
test('ロックが取れなければ書き込まない', () => {
  const e=environment({lockUnavailable:true}); assert.equal(e.lend('PC-0001',1011,due,'検証').ok,false);
  assert.equal(e.sheets.lendings.getLastRow(),1);
});
test('端末状態更新失敗時に台帳を取消', () => {
  const e=environment({failStatusOnce:true}); const r=e.lend('PC-0001',1011,due,'検証');
  assert.equal(r.ok,false); assert.equal(e.sheets.devices.rows[1][4],'AVAILABLE');
  assert.equal(e.sheets.lendings.getLastRow(),1);
});
test('復旧失敗後も台帳照合で追加貸出を拒否', () => {
  const e=environment({failStatusOnce:true,failClearOnce:true});
  assert.equal(e.lend('PC-0001',1011,due,'検証').ok,false);
  assert.equal(e.sheets.lendings.getLastRow(),2);
  assert.match(e.lend('PC-0001',1024,due,'出張').message,/管理情報/);
});

let failed=0;
for (const t of tests) {
  try {t.fn(); console.log('PASS',t.name);} catch(e) {failed++; console.error('FAIL',t.name,e.stack);}
}
console.log(`${tests.length-failed}/${tests.length} passed`);
if (failed) process.exitCode=1;
