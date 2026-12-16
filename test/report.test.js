const test = require('node:test');
const assert = require('node:assert/strict');
const {readFileSync} = require('node:fs');
const {sample,report,output,parse} = require('../docs/core');
const ok = report(sample,{T07:'payment'});
test('sample matches the downloadable input',()=>{
  assert.equal(readFileSync('examples/input.csv','utf8').trim().replaceAll('\r',''),sample);
});
test('pending review blocks both exports',()=>assert.throws(()=>output(report(sample))));
test('fees, transfers and duplicate omitted',()=>{
  assert.equal(ok.events.length,16);
  assert.equal(ok.rows.length,6);
  assert.equal(ok.payment,4360075);
  assert.equal(ok.accrual,4385050);
  assert.equal(ok.rows[1].payment,920050);
});
test('split payment',()=>assert.deepEqual(ok.rows[0].ids,['T01','T02','T08']));
test('payment without a current accrual',()=>assert.equal(ok.rows[4].accrual,0));
test('skipped decision',()=>assert.equal(report(sample,{T07:'skip'}).payment,3715075));
test('comma, BOM and CRLF',()=>assert.equal(report('\uFEFF'+sample.replaceAll('.',',').replaceAll('\n','\r\n')).payment,3715075));
test('demo exports match fixtures',()=>{
  for (const [format,file] of [['xml','demo-4df.xml'],['csv','demo-register.csv']])
    assert.equal(output(ok)[format].replaceAll('\r',''),readFileSync('examples/'+file,'utf8').trim().replaceAll('\r',''));
});
for (const [from,to] of [['T01','T02'],['04-02','04-31'],['04-02','05-02'],['D01','INVALID'],
  ['D01','<xml>'],['D01','D00'],['accrual','salary'],['12800.00','-5.00'],['12800.00','0.00'],
  ['12800.00','0.005'],['12800.00','=1+1'],['id;','ID;']]) {
  test('reject '+to,()=>assert.throws(()=>parse(sample.replace(from,to))));
}
test('no output with only fees',()=>assert.throws(()=>output(report(sample.split('\n')[0]+'\nT01;2026-04-01;D00;fee;1.00'))));
test('same amount with separate IDs is valid',()=>{
  assert.equal(report(sample+'\nT99;2026-04-07;D02;payment;9200.50').rows[1].payment,1840100);
});
