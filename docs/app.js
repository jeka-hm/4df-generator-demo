'use strict';
const $ = id => document.getElementById(id);
const {sample,report,output,types} = FourDF;
const fmt = cents => (cents/100).toLocaleString('uk-UA',{minimumFractionDigits:2,maximumFractionDigits:2});
const labels = {...types,duplicate:'Повтор ID',skip:'Пропущено'};
let data = sample, decisions = {}, page = 'registry';

function save(name,text,mime) {
  const link = document.createElement('a');
  link.href = URL.createObjectURL(new Blob([text],{type:mime+';charset=utf-8'}));
  link.download = name;
  link.click();
  setTimeout(()=>URL.revokeObjectURL(link.href),3000);
}

function table(headers,rows,numbers,total) {
  const cell = (tag,x,i) => '<'+tag+(numbers.includes(i)?' class="num"':'')+'>'+x+'</'+tag+'>';
  const line = row => row.map((x,i)=>cell('td',x,i)).join('');
  return '<table><thead><tr>'+headers.map((x,i)=>cell('th',x,i)).join('')+'</tr></thead><tbody>'+
    rows.map(row=>'<tr'+(row.includes(labels.review)?' class="pending"':'')+'>'+line(row)+'</tr>').join('')+
    '</tbody>'+(total?'<tfoot><tr>'+line(total)+'</tr></tfoot>':'')+'</table>';
}

function render() {
  const r = report(data,decisions);
  const current = r.events.find(x=>x.status==='review');
  const ready = !current && r.rows.length>0;
  const count = r.events.filter(x=>['fee','transfer','duplicate','skip'].includes(x.status)).length;
  $('stats').innerHTML = [['Виплачено, грн',fmt(r.payment)],['Нараховано, грн',fmt(r.accrual)],
    ['Отримувачі',r.rows.length],['Пропущено рядків',count]].map(([k,v])=>'<div>'+k+'<b>'+v+'</b></div>').join('');
  $('notice').className = current?'flex':'flex done';
  if (current) {
    $('notice').innerHTML = '<div><b>Платіж без категорії · '+current.id+' → '+current.party+' · '+fmt(current.cents)+
      ' грн</b>Це оплата послуг ФОП? Перевірте підставу платежу. Залишилось рішень: '+r.pending+
      '</div><div class="buttons"><button id="skip">Пропустити</button><button class="primary" id="include">Врахувати</button></div>';
    const decide = status => { decisions[current.id]=status; render(); };
    $('skip').onclick = ()=>decide('skip');
    $('include').onclick = ()=>decide('payment');
  } else {
    $('notice').innerHTML = '<b>'+(ready?'✓ Реєстр готовий. Можна зберегти XLSX, CSV або XML.':'Немає виплат або нарахувань для експорту.')+'</b>';
    if (Object.keys(decisions).length) {
      $('notice').innerHTML += '<button id="undo">Переглянути рішення</button>';
      $('undo').onclick = ()=>{decisions={};render();};
    }
  }
  for (const id of ['registry','source','preview']) {
    $(id).setAttribute('aria-pressed',String(page===id));
    $(id).onclick = ()=>{page=id;render();};
  }
  $('source').textContent = 'Операції ('+r.events.length+')';
  const content = $('content');
  if (page==='registry') {
    content.innerHTML = table(['Отримувач','Ознака','Нараховано (3а)','Виплачено (3)','Операції'],
      r.rows.map(x=>[x.party,157,fmt(x.accrual),fmt(x.payment),x.ids.join(' · ')]),[2,3],
      ['Разом','',fmt(r.accrual),fmt(r.payment),'']);
  } else if (page==='source') {
    content.innerHTML = table(['ID','Дата','Код','Тип','Сума, грн','Результат'],
      r.events.map(x=>[x.id,x.date,x.party,types[x.type],fmt(x.cents),labels[x.status]+
        (x.type==='review' && ['payment','skip'].includes(x.status)?' (вручну)':'')]),[4]);
  } else {
    const pre = document.createElement('pre');
    pre.textContent = ready ? output(r).xml : 'Для XML потрібен заповнений реєстр без відкритих питань.';
    content.replaceChildren(pre);
  }
  $('info').textContent = ready?'Демонстраційні файли · квітень 2026':'Експорт доступний після перевірки виплат.';
  $('xlsx').disabled = $('xml').disabled = $('csv').disabled = !ready;
  $('xlsx').onclick = ()=>downloadBook('demo-register',Banks.register(r));
  $('xml').onclick = ()=>save('demo-4df.xml',output(r).xml,'application/xml');
  $('csv').onclick = ()=>save('demo-register.csv','\uFEFF'+output(r).csv,'text/csv');
}

function start(csv,summary='Імпортовано CSV.') {
  FourDF.parse(csv);
  $('sources').textContent=summary;
  $('problem').textContent='';
  data=csv;
  decisions={};
  page='registry';
  render();
}
async function downloadBook(name,buffer) {
  try {save(name+'.xlsx',await buffer,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');}
  catch { $('problem').textContent='Не вдалося створити XLSX.'; }
}
const kinds=Object.keys(Banks.names);
for(const key of kinds) $(key).onclick=()=>downloadBook(key,Banks.template(key));
async function loadExcel(files) {
  $('problem').textContent='';
  $('excel').disabled=$('run').disabled=true;
  try {
    if(files && (files.length>3 || files.some(f=>f.size>500000))) throw Error('До трьох файлів по 500 КБ.');
    const buffers=await Promise.all(files?files.map(f=>f.arrayBuffer()):kinds.map(Banks.template));
    const result=await Banks.combine(buffers);
    start(result.csv,result.summary);
  } catch(e) {
    $('problem').textContent='Імпорт скасовано. Попередні дані збережено. '+e.message;
  } finally { $('excel').disabled=$('run').disabled=false; }
}
$('excel').onclick=()=>$('books').click();
$('books').onchange=()=>{
  const files=Array.from($('books').files);
  $('books').value='';
  if(files.length) loadExcel(files);
};
$('run').onclick=$('reset').onclick=()=>loadExcel();
$('import').onclick = ()=>{
  $('data').value=data;
  $('file').value='';
  $('error').textContent='';
  $('modal').showModal();
};
$('cancel').onclick = ()=>$('modal').close();
$('template').onclick = ()=>save('demo-input.csv',sample,'text/csv');
$('file').onchange = async e=>{
  const file=e.target.files[0];
  if (!file) return;
  $('data').value='';
  $('error').textContent='';
  try {
    if (file.size>150000) throw Error();
    $('data').value=await file.text();
  } catch { $('error').textContent='Перевірте файл CSV. Максимум 150 КБ.'; }
};
$('apply').onclick = ()=>{
  try { start($('data').value); $('modal').close(); }
  catch (err) { $('error').textContent=err.message; }
};
start(sample,'Вбудований приклад. Натисніть «Обробити три зразки», щоб зчитати XLSX у браузері.');
