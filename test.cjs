const assert = require('node:assert/strict');
const {Client}=require('@modelcontextprotocol/sdk/client/index.js');
const {StdioClientTransport}=require('@modelcontextprotocol/sdk/client/stdio.js');
const {spawnSync}=require('node:child_process');
const path=require('node:path');
async function check(name,count,expected){
 const client=new Client({name:'smoke',version:'1.0'});
 try {
  await client.connect(new StdioClientTransport({command:process.execPath,args:[path.join(__dirname,name,'server.cjs')],env:process.env}));
  const {tools}=await client.listTools();
  assert.equal(new Set(tools.map(t=>t.name)).size,count);
  assert.ok(tools.some(t=>t.name===expected));
  console.log(name,count,'tools OK');
 } finally {await client.close()}
}
(async()=>{
 const py=spawnSync(process.env.ENDNOTE_PYTHON||'python.exe',['-I','-B','-c',"import ast,pathlib; [ast.parse(f.read_text(encoding='utf-8-sig')) for f in pathlib.Path('endnote-wps').glob('*.py')]"],{cwd:__dirname});
 assert.equal(py.status,0,String(py.error||py.stderr));
 await check('endnote-wps',10,'wps_endnote_insert_group');
 await check('mathtype-wps',5,'wps_mathtype_native');
})().catch(e=>{console.error(e);process.exitCode=1});
