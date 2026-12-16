const test=require('node:test');
const assert=require('node:assert/strict');
const banks=require('../docs/banks');
const core=require('../docs/core');
const Excel=require('../docs/vendor/exceljs.min.js');
const files=Promise.all(['privat','mono','accrual'].map(banks.template));

async function monoGrid() {
  const book=new Excel.Workbook();
  await book.xlsx.load((await files)[1]);
  return book.worksheets[0].getSheetValues().slice(1).map(row=>row.slice(1));
}
test('monobank has a title, 14 fields and signed amounts',async()=>{
  const [title,header,...rows]=await monoGrid();
  assert.equal(title.length,1);
  assert.equal(header.length,14);
  assert.equal(header.includes('ID'),false);
  assert.match(header[13],/Залишок/);
  for(const row of rows) {
    assert.equal(row.length,14);
    assert.match(row[5],/^D\d\d$/);
    assert.match(row[6],/^DEMO-IBAN-/);
    assert.equal(row[7]<0,row[2]==='дебет');
    assert.equal(row[7],row[8]);
  }
});
test('monobank rejects conflicting sign and direction',async()=>{
  const grid=await monoGrid();
  grid[3][7]*=-1;
  assert.throws(()=>banks.normalize(grid),/monobank/);
});
test('monobank can import without an ID field or document reference',async()=>{
  const grid=await monoGrid();
  grid[3][3]='Оплата послуг';
  assert.match(banks.normalize(grid).lines[0],/^T80003;.*;payment;/);
});

test('two statement layouts and accruals reproduce the sample in any order',async()=>{
  const [p,m,a]=await files;
  assert.equal((await banks.combine([a,m,p])).csv,core.sample);
  for(const book of [p,m]) assert.equal((await banks.read(book)).credits,1);
});
test('separate banks never invent accruals',async()=>{
  for(const book of (await files).slice(0,2)) {
    const r=core.report((await banks.combine([book])).csv);
    assert.equal(r.accrual,0);
    assert.ok(r.payment>0);
  }
});
test('reordering headers and changing amount recalculates payment',()=>{
  const headers=['Сума','Дата проводки','Валюта','ЄДРПОУ','Референс','Призначення платежу'];
  const got=banks.normalize([[],headers,['-1 123,45','01.04.2026','UAH','D01','T99','Оплата послуг']]);
  assert.equal(got.lines[0],'T99;2026-04-01;D01;payment;1123.45');
});
test('unknown purpose goes to review',()=>{
  const grid=[['Дата операції','Вид операції','Деталі операції','ЄДРПОУ контрагента','Сума в валюті рахунку','Валюта операції','ID'],
    ['2026-04-12','Дебет','Інше','D03',10,'UAH','T01']];
  assert.match(banks.normalize(grid).lines[0],/review/);
  grid[1][1]='?';
  assert.throws(()=>banks.normalize(grid));
});
test('reject repeated sources, missing bank and invalid XLSX',async()=>{
  const [p,,a]=await files;
  await assert.rejects(banks.combine([p,p]));
  await assert.rejects(banks.combine([a]));
  await assert.rejects(banks.combine([Buffer.from('invalid')]));
});
test('Excel register agrees with XML totals',async()=>{
  const r=core.report((await banks.combine(await files)).csv,{T07:'payment'});
  const wb=new Excel.Workbook();
  await wb.xlsx.load(await banks.register(r));
  assert.deepEqual(wb.worksheets[0].getRow(12).values.slice(3,5),[43850.50,43600.75]);
});
