'use strict';

// Only synthetic identifiers and a closed set of event types are accepted.
const FourDF = (() => {
  const header = 'id;date;party;type;amount';
  const sample = header + '\n' + [
    'T01;2026-04-02;D01;accrual;12800.00',
    'T02;2026-04-03;D01;payment;7800.00',
    'T03;2026-04-05;D02;accrual;9200.50',
    'T04;2026-04-07;D02;payment;9200.50',
    'T04;2026-04-07;D02;payment;9200.50',
    'T05;2026-04-08;D00;fee;49.00',
    'T06;2026-04-11;D03;accrual;6450.00',
    'T07;2026-04-12;D03;review;6450.00',
    'T08;2026-04-13;D01;payment;5000.00',
    'T09;2026-04-16;D00;transfer;15000.00',
    'T10;2026-04-19;D04;accrual;8300.00',
    'T11;2026-04-21;D04;payment;4300.00',
    'T12;2026-04-23;D05;payment;3750.25',
    'T13;2026-04-24;D06;accrual;7100.00',
    'T14;2026-04-26;D06;payment;7100.00',
    'T15;2026-04-28;D00;fee;35.00'
  ].join('\n');
  const types = {payment:'Виплата', accrual:'Нарахування', review:'Без категорії',
    transfer:'Власний переказ', fee:'Комісія'};
  const money = n => Math.floor(n / 100) + '.' + String(n % 100).padStart(2,'0');

  function parse(csv) {
    const lines = csv.replace(/^\uFEFF/,'').trim().split(/\r?\n/);
    if (lines.shift() !== header || !lines.length || lines.length > 2000)
      throw Error('Потрібен заголовок із шаблону та від 1 до 2000 рядків.');
    const ids = new Map();
    return lines.map((line,i) => {
      const fail = msg => { throw Error('Рядок ' + (i+2) + '. ' + msg); };
      const fields = line.split(';');
      const [id,date,party,type,amount] = fields;
      if (fields.length !== 5 || !/^T\d{2,5}$/.test(id) || !/^D\d{2}$/.test(party))
        fail('Використовуйте лише тестові коди T01–T99999 і D00–D99.');
      if (!/^2026-04-(0[1-9]|[12]\d|30)$/.test(date)) fail('Дата має належати квітню 2026 року.');
      if (!Object.hasOwn(types,type) || (party === 'D00') !== ['fee','transfer'].includes(type))
        fail('Перевірте тип операції та код отримувача.');
      if (!/^\d{1,8}[.,]\d{2}$/.test(amount)) fail('Вкажіть суму з двома знаками після коми.');
      const cents = Number(amount.replace(/[.,]/,''));
      if (!cents) fail('Сума має бути додатною.');
      const key = [date,party,type,cents].join('|');
      const duplicate = ids.has(id);
      if (duplicate && ids.get(id) !== key) fail('Один ID позначає різні операції.');
      ids.set(id,key);
      return {id,date,party,type,cents,duplicate};
    });
  }

  function report(csv, choices = {}) {
    const groups = new Map();
    const events = parse(csv).map(row => {
      const {id,party,type,cents,duplicate} = row;
      let status = duplicate ? 'duplicate' : type;
      if (status === 'review' && ['payment','skip'].includes(choices[id])) status = choices[id];
      if (['accrual','payment'].includes(status)) {
        if (!groups.has(party)) groups.set(party,{party,accrual:0,payment:0,ids:[]});
        const group = groups.get(party);
        group[status] += cents;
        group.ids.push(id);
      }
      return {...row,status};
    });
    const rows = [...groups.values()].sort((a,b)=>a.party.localeCompare(b.party));
    const sum = key => rows.reduce((n,r)=>n+r[key],0);
    return {events,rows,accrual:sum('accrual'),payment:sum('payment'),
      pending:events.filter(r=>r.status==='review').length};
  }

  function output(r) {
    if (r.pending || !r.rows.length) throw Error('Перевірте операції перед експортом.');
    const xml = ['<?xml version="1.0" encoding="UTF-8"?>',
      '<Demo4DF period="2026-04" currency="UAH" filing="false">',
      ...r.rows.map(x=>'  <Row party="'+x.party+'" code="157" accrued="'+money(x.accrual)+
        '" paid="'+money(x.payment)+'" sources="'+x.ids.join(' ')+'"/>'),
      '  <Total accrued="'+money(r.accrual)+'" paid="'+money(r.payment)+'"/>','</Demo4DF>'].join('\n');
    const csv = ['Отримувач;Ознака;Нараховано;Виплачено;Операції',
      ...r.rows.map(x=>[x.party,157,money(x.accrual),money(x.payment),x.ids.join(' ')].join(';')),
      ['Разом','',money(r.accrual),money(r.payment),''].join(';')].join('\r\n').replaceAll('.',',');
    return {xml,csv};
  }
  return {sample,types,money,parse,report,output};
})();
if (typeof module !== 'undefined') module.exports = FourDF;
