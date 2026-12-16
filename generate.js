'use strict';
const fs = require('node:fs');
const {sample,report,output} = require('./docs/core');
const args = process.argv.slice(2);
const csv = args.length ? fs.readFileSync(args.shift(),'utf8') : sample;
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
fs.mkdirSync('out',{recursive:true});
fs.writeFileSync('out/demo-4df.xml',result.xml);
fs.writeFileSync('out/demo-register.csv','\uFEFF'+result.csv);
console.log('Created out/demo-4df.xml and out/demo-register.csv');
