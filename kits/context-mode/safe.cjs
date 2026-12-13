'use strict';
// Restrict both discovery and actual calls. No execution, upgrades, purge or URL fetching.
const path=require('node:path'),rl=require('node:readline'),{spawn}=require('node:child_process');
const allowed=new Set(['ctx_index','ctx_search','ctx_stats']);
const child=spawn(process.execPath,[path.join(__dirname,'node_modules','context-mode','server.mjs'),'--agent','codex'],{stdio:['pipe','pipe','inherit'],windowsHide:true});
const send=o=>process.stdout.write(JSON.stringify(o)+'\n');
const own=(o,k)=>Object.prototype.hasOwnProperty.call(o,k);
const lists=new Set();
rl.createInterface({input:process.stdin}).on('line',line=>{
 let m;
 try { m=JSON.parse(line) } catch {return}
 if(!m || Array.isArray(m)||m.jsonrpc!=='2.0')return;
 const p=m.params||{},a=p.arguments||{};
 let ok=['initialize','notifications/initialized','notifications/cancelled','ping','tools/list'].includes(m.method);
 if(m.method==='tools/call' && allowed.has(p.name)){
   ok=true;
   if(p.name==='ctx_index')ok=typeof a.path==='string' && path.isAbsolute(a.path) && !/^[\\/]{2}/.test(a.path) && Object.keys(a).every(k=>k==='path'||k==='source');
 }
 if(!ok){if(own(m,'id'))send({jsonrpc:'2.0',id:m.id,error:{code:-32601,message:'Tool or input not permitted'}});return}
 if(m.method==='tools/list')lists.add(m.id);
 child.stdin.write(JSON.stringify(m)+'\n');
}).on('close',()=>child.stdin.end());
rl.createInterface({input:child.stdout}).on('line',line=>{
 let m;
 try{m=JSON.parse(line)}catch{return}
 if(m.method)return;
 if(lists.delete(m.id)&&m.result){
  m.result.tools=m.result.tools.filter(t=>allowed.has(t.name));
  for(const t of m.result.tools)if(t.name==='ctx_index'){
    t.description='Index a large local text file by absolute path for ctx_search. Only use on files authorized for this task. No URL, commands or inline content.';
    t.inputSchema={type:'object',properties:{path:{type:'string'},source:{type:'string'}},required:['path'],additionalProperties:false};
  }
 }
 send(m)
});
child.on('exit',c=>process.exit(c??1));

