'use strict';

const Banks = (() => {
  const Excel = typeof module === 'undefined' ? ExcelJS : require('./vendor/exceljs.min.js');
  const core = typeof module === 'undefined' ? FourDF : require('./core');
  const layouts = {
    privat: ['№','Дата проводки','Час проводки','Сума','Валюта','Призначення платежу',
      'ЄДРПОУ','Назва контрагента','Рахунок контрагента','МФО контрагента','Референс'],
    shortPrivat: ['Дата проводки','Сума','Валюта','Призначення платежу','ЄДРПОУ','Референс'],
    mono: ['Дата \nоперації','Час \nоперації','Вид операції \n(дебет/кредит)','Деталі операції',
      'Контрагент','ЄДРПОУ \nконтрагента','IBAN \nконтрагента','Сума в валюті \nрахунку',
      'Сума в валюті \nоперації','Валюта операції','Курс',
      'Еквівалент суми \nза курсом НБУ на \nдату операції (для зарахувань)',
      'Сума комісій в \nвалюті рахунку','Залишок після \nоперації в валюті \nрахунку'],
    legacy: ['Дата операції','Вид операції','Деталі операції','ЄДРПОУ контрагента','Сума в валюті рахунку','Валюта операції','ID'],
    accrual: ['Документ','Дата нарахування','Код','Нараховано, грн']
  };
  const names = {privat:'ПриватБанк',mono:'monobank',accrual:'Нарахування'};
  const purposes = {payment:'Оплата послуг',fee:'Комісія банку',transfer:'Власні кошти',review:'За договором'};
  const clean = value => String(value ?? '').trim().toLowerCase().replace(/\s+/g,' ');

  function workbook(title, headers, data, pos, amounts) {
    const book = new Excel.Workbook();
    book.creator = '4DF Demo';
    const sheet = book.addWorksheet(title, {views:[{state:'frozen',ySplit:pos,showGridLines:false}]});
    sheet.getCell('A2').value = title+' / Демо за квітень 2026 року';
    sheet.getCell('A2').font = {bold:true,size:14,color:{argb:'FF155649'}};
    const row = sheet.getRow(pos);
    row.values=headers;
    row.height=24;
    row.eachCell((cell,col)=>{
      cell.font={bold:true,color:{argb:'FFFFFFFF'}};
      cell.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF174940'}};
      cell.alignment={vertical:'middle',horizontal:'center'};
      sheet.getColumn(col).width=Math.max(20,String(cell.value).length+8);
    });
    for(const record of data) {
      const line=sheet.addRow(record);
      for(const col of amounts) line.getCell(col).numFmt='#,##0.00';
      line.height=18;
    }
    return book.xlsx.writeBuffer();
  }

  // Build a clean workbook. Only the layout is modelled on the bank export.
  function monoTemplate() {
    const book=new Excel.Workbook();
    book.creator=book.lastModifiedBy='4DF Demo';
    const sheet=book.addWorksheet('Sheet1');
    sheet.properties.defaultColWidth=9;
    [10,9,16,36,23,13,31,16,16,16,16,16,16,16].forEach((width,i)=>{
      sheet.getColumn(i+1).width=width;
    });
    sheet.addRow(['ФОП Демо Навчальний Приклад, Виписка за рахунком DEMO-ACCOUNT за період з 01.04.2026 по 30.04.2026']);
    sheet.addRow(layouts.mono);
    for(const n of [1,2]) {
      const row=sheet.getRow(n);
      row.height=n===1?15:90;
      row.eachCell(cell=>{
        cell.font={name:'Calibri',size:11,bold:true,color:{argb:'FFFFFFFF'}};
        cell.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF999999'}};
        cell.alignment={horizontal:'left',vertical:'middle',wrapText:n===2};
      });
    }
    const times={T04:'09:32:16',T05:'12:15:24',T07:'10:48:07',T08:'16:30:15',T14:'13:08:45'};
    let balance=5000000;
    const records=[];
    for(const {id,date,party,type,cents,duplicate} of core.parse(core.sample)) {
      if(!times[id]) continue;
      // T04 intentionally appears twice in the export, but was charged once.
      if(!duplicate) balance-=cents;
      records.push([date.split('-').reverse().join('.'),times[id],'дебет',purposes[type]+' №'+id,
        party==='D00'?'Демо Банк':'ФОП Приклад '+party,party,'DEMO-IBAN-'+party,
        -cents/100,-cents/100,'UAH','-','-','-',balance/100]);
    }
    records.push(['30.04.2026','15:02:09','кредит','Надходження №T16','Демо Клієнт','D09',
      'DEMO-IBAN-D09',100,100,'UAH','-','-','-',balance/100+100]);
    for(const values of records.reverse()) sheet.addRow(values);
    return book.xlsx.writeBuffer();
  }

  function privatTemplate() {
    const book=new Excel.Workbook();
    book.creator=book.lastModifiedBy='4DF Demo';
    const sheet=book.addWorksheet('Лист1');
    [14,18,16,16,12,30,15,26,26,22,16].forEach((width,i)=>{
      sheet.getColumn(i+1).width=width;
    });
    const times={T02:'11:03:14',T09:'10:21:50',T11:'12:26:40',T12:'15:07:27',T15:'17:15:23'};
    const rows=core.parse(core.sample).filter(r=>times[r.id]).map(r=>({
      id:r.id,day:r.date.split('-').reverse().join('.'),time:times[r.id],
      amount:-r.cents,party:r.party,purpose:purposes[r.type]
    }));
    rows.push({id:'T17',day:'30.04.2026',time:'14:35:08',amount:10000,
      party:'D09',purpose:'Надходження'});
    rows.reverse();
    const opening=6000000;
    const debit=rows.filter(r=>r.amount<0),credit=rows.filter(r=>r.amount>0);
    const sum=list=>list.reduce((total,r)=>total+r.amount,0);
    const money=n=>(n/100).toLocaleString('uk-UA',{minimumFractionDigits:2,maximumFractionDigits:2})
      .replace(/\s/g,' ').replace(',','.');
    const totals=list=>money(sum(list))+' (Операцій: '+list.length+')';
    const meta={
      A2:'АТ КБ "ПРИВАТБАНК", ЄДРПОУ DEMO-BANK',G2:'від 01.05.2026 09:30',
      A3:'Відділення "Демо №TEST"',A4:'Приклад Навчальний Демо ФОП, РНОКПП DEMO-OWNER',
      A5:'Поточний рахунок № DEMO-ACCOUNT, валюта UAH/980',
      A6:'Дата останньої операції: '+rows[0].day,
      E8:'Заключна виписка за період з 01.04.2026 по 30.04.2026',
      A10:'Вхідний залишок:'+money(opening),A11:'Вихідний залишок:'+money(opening+sum(rows)),
      G10:'Разом за кредитом:'+totals(credit),G11:'Разом за дебетом:'+totals(debit)
    };
    for(const [key,text] of Object.entries(meta)) {
      const cell=sheet.getCell(key);
      cell.value=text;
      cell.font={name:'Calibri',size:11};
    }
    const header=sheet.getRow(14);
    header.values=layouts.privat;
    const edge={style:'thin'};
    header.eachCell(cell=>{
      cell.font={name:'Arial',size:10,bold:true};
      cell.border={top:edge,bottom:edge,left:edge,right:edge};
    });
    for(const {id,day,time,amount,party,purpose} of rows) {
      const name=party!=='D00'?'ФОП Приклад '+party: id==='T09'?'Власний рахунок':'Демо Банк';
      const line=sheet.addRow(['DOC-'+id,day,time,amount/100,'UAH',purpose,party,name,
        'DEMO-IBAN-'+party,'DEMO-MFO',id]);
      line.eachCell(cell=>{cell.font={name:'Arial',size:10};});
    }
    return book.xlsx.writeBuffer();
  }

  function template(kind) {
    if(kind==='mono') return monoTemplate();
    if(kind==='privat') return privatTemplate();
    const data=[];
    for (const {id,date,party,type,cents} of core.parse(core.sample)) {
      if(type!=='accrual') continue;
      const day=new Date(date+'T00:00:00Z');
      const value=cents/100;
      data.push([id,day,party,value]);
    }
    return workbook(names[kind],layouts[kind],data,5,[4]);
  }

  function normalize(grid) {
    let kind, indexes, at;
    for (let i=0;i<Math.min(grid.length,40);i++) {
      const head=grid[i].map(clean);
      kind=Object.keys(layouts).find(k=>layouts[k].every(h=>head.includes(clean(h))));
      if(!kind) continue;
      indexes=layouts[kind].map(h=>{
        const n=head.indexOf(clean(h));
        if(n!==head.lastIndexOf(clean(h))) throw Error('Повтор заголовка колонки.');
        return n;
      });
      at=i;
      break;
    }
    if(!kind) throw Error('Невідомий формат XLSX. Використайте один із трьох демошаблонів.');
    const legacy=kind==='legacy';
    const shortPrivat=kind==='shortPrivat';
    if(shortPrivat) kind='privat';
    if(legacy) kind='mono';
    const lines=[];
    let credits=0;
    for(let i=at+1;i<grid.length;i++) {
      const row=indexes.map(n=>grid[i][n]);
      if(row.every(v=>v==null || v==='')) continue;
      const fail=()=>{throw Error(names[kind]+', рядок '+(i+1)+'. Перевірте дату, код, валюту, напрям та суму.');};
      let id,date,party,amount,currency='UAH',purpose,side;
      if(shortPrivat) [date,amount,currency,purpose,party,id]=row;
      else if(kind==='privat') [,date,,amount,currency,purpose,party,,,,id]=row;
      if(legacy) [date,side,purpose,party,amount,currency,id]=row;
      if(kind==='mono' && !legacy) {
        [date,,side,purpose,,party,,amount,,currency]=row;
        const ref=String(purpose).match(/ №(T\d{2,5})$/);
        id=ref ? ref[1] : 'T'+(80000+i);
        purpose=String(purpose).replace(/ №T\d{2,5}$/,'');
      }
      if(kind==='accrual') [id,date,party,amount]=row;
      if(date instanceof Date) date=date.toISOString().slice(0,10);
      else date=String(date).trim().replace(/^(\d\d)\.(\d\d)\.(\d{4})$/,'$3-$2-$1');
      const raw=String(amount).replace(/[ \u00a0]/g,'').replace(',','.');
      if(!/^-?\d{1,8}(\.\d{1,2})?$/.test(raw) || !Number(raw) || currency!=='UAH' ||
        !/^T\d{2,5}$/.test(id) || !/^D\d{2}$/.test(party) || !/^2026-04-(0[1-9]|[12]\d|30)$/.test(date)) fail();
      if(kind==='mono' && !['дебет','кредит'].includes(clean(side))) fail();
      if(kind==='mono' && clean(side)==='кредит' && Number(raw)<0) fail();
      if(kind==='mono' && !legacy && clean(side)==='дебет' && Number(raw)>0) fail();
      if((kind==='privat' && Number(raw)>0) || clean(side)==='кредит') {credits++; continue;}
      if(kind==='accrual' && Number(raw)<0) fail();
      const type=kind==='accrual'?'accrual':Object.keys(purposes).find(k=>clean(purposes[k])===clean(purpose)) || 'review';
      const line=[id,date,party,type,Math.abs(Number(raw)).toFixed(2)].join(';');
      try {core.parse('id;date;party;type;amount\n'+line);} catch {fail();}
      lines.push(line);
    }
    if(!lines.length) throw Error(names[kind]+'. Немає рядків для реєстру.');
    return {kind,lines,credits};
  }

  async function read(buffer) {
    if(buffer.byteLength>500000) throw Error('Ліміт для демофайлу — 500 КБ.');
    const book=new Excel.Workbook();
    await book.xlsx.load(buffer);
    const sheet=book.worksheets[0];
    if(!sheet || book.worksheets.length!==1 || sheet.rowCount>2050 || sheet.columnCount>50)
      throw Error('Потрібен один аркуш за зразком.');
    const grid=[];
    for(let i=1;i<=sheet.rowCount;i++) grid.push(sheet.getRow(i).values.slice(1));
    return normalize(grid);
  }

  async function combine(buffers) {
    if(!buffers.length || buffers.length>3) throw Error('Виберіть від одного до трьох XLSX.');
    const sources=await Promise.all(buffers.map(read));
    if(new Set(sources.map(x=>x.kind)).size!==sources.length) throw Error('Виберіть по одному файлу кожного типу.');
    if(!sources.some(x=>x.kind!=='accrual')) throw Error('Додайте хоча б одну виписку.');
    const lines=sources.flatMap(x=>x.lines).sort((a,b)=>a.split(';')[0].localeCompare(b.split(';')[0]));
    const csv=['id;date;party;type;amount',...lines].join('\n');
    core.parse(csv);
    return {csv,summary:sources.map(x=>names[x.kind]+' ('+x.lines.length+')').join(', ')+
      '. Відкинуто надходжень: '+sources.reduce((n,x)=>n+x.credits,0)+'.'+
      (sources.some(x=>x.kind==='accrual')?'':' Нарахування не завантажено. Показано лише виплати.')};
  }

  function register(report) {
    core.output(report);
    return workbook('Реєстр 4ДФ',['Код','Ознака','Нараховано, грн','Виплачено, грн','Операції'],
      [...report.rows.map(r=>[r.party,157,r.accrual/100,r.payment/100,r.ids.join(' ')]),
        ['Разом',null,report.accrual/100,report.payment/100,null]],5,[3,4]);
  }
  return {read,normalize,combine,template,register,names};
})();
if(typeof module!=='undefined') module.exports=Banks;
