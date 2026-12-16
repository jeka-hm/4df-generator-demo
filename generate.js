'use strict';
const fs = require('node:fs');
const {report,output} = require('./docs/core');
const Banks = require('./docs/banks');
async function main(args) {
const files=[];
while(args.length && !args[0].includes('=')) files.push(args.shift());
let csv;
if(files.length===1 && /\.csv$/i.test(files[0])) csv=fs.readFileSync(files[0],'utf8');
else {
  if(files.length>3 || files.some(f=>!f.endsWith('.xlsx') || fs.statSync(f).size>500000))
    throw Error('Expected up to three demo .xlsx files (500 KB each).');
  if(!files.length) {
    fs.mkdirSync('out',{recursive:true});
    for(const key of Object.keys(Banks.names)) {
      const path='out/'+key+'.xlsx';
      fs.writeFileSync(path,await Banks.template(key));
      files.push(path);
    }
  }
  const result=await Banks.combine(files.map(f=>fs.readFileSync(f)));
  console.log(result.summary);
  csv=result.csv;
}
const choices = {};
for (const arg of args) {
  if (!/^T\d{2,5}=(payment|skip)$/.test(arg)) throw Error('Use T07=payment or T07=skip');
  const [id,action] = arg.split('=');
  if (choices[id]) throw Error('Repeated decision');
  choices[id]=action;
}
if (!process.argv[2]) choices.T07='payment';
const r = report(csv,choices);
for (const id of Object.keys(choices)) {
  if (!r.events.some(x=>x.id===id && x.type==='review')) throw Error('Unknown review ID');
}
if (r.pending) throw Error('Review: '+r.events.filter(x=>x.status==='review').map(x=>x.id).join(', '));
const result=output(r);
const register=await Banks.register(r);
fs.mkdirSync('out',{recursive:true});
fs.writeFileSync('out/demo-register.xlsx',register);
fs.writeFileSync('out/demo-4df.xml',result.xml);
fs.writeFileSync('out/demo-register.csv','\uFEFF'+result.csv);
console.log('Created out/demo-4df.xml, out/demo-register.xlsx and out/demo-register.csv');
}
main(process.argv.slice(2)).catch(e=>{console.error(e.message);process.exitCode=1;});
