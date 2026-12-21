'use strict';
const { Server } = require('@modelcontextprotocol/sdk/server/index.js');
const { StdioServerTransport } = require('@modelcontextprotocol/sdk/server/stdio.js');
const { ListToolsRequestSchema, CallToolRequestSchema } = require('@modelcontextprotocol/sdk/types.js');
const fs = require('node:fs');
const path = require('node:path');
const {spawn} = require('node:child_process');
const file = {type:'string',description:'Absolute local drive path to a .docx file'};
const tex = {type:'string', minLength:1,maxLength:2048,description:'Single MathType-compatible LaTeX expression, without $ delimiters. Use ASCII TeX commands.'};
const definitions = {
 list:{name:'wps_mathtype_list',description:'List existing inline editable MathType Equation.DSMT4 objects in a saved DOCX using WPS. Does not edit. Index is WPS InlineShapes collection index (not formula number).',properties:{input_path:file}},
 insert:{name:'wps_mathtype_insert',description:'Default for inline symbols, variables and short expressions in prose. Keep in the text line without numbering. Use wps_mathtype_native for standalone equations. Use WPS to replace one unique dedicated [[MT:tag]] placeholder with an editable MathType OLE equation in a new DOCX copy. No surrounding paragraph replacement. Never overwrites source/output.',properties:{input_path:file,output_path:file,marker:{type:'string',pattern:'^\\[\\[MT:[A-Za-z0-9_-]{1,64}\\]\\]$'},latex:tex}},
 replace:{name:'wps_mathtype_replace',description:'Use WPS to edit one existing inline MathType OLE equation in a new DOCX copy, leaving adjacent numbering alone. First list the same saved file to obtain shape_index and expected_start. Never overwrites source/output.',properties:{input_path:file,output_path:file,shape_index:{type:'integer',minimum:1},expected_start:{type:'integer',minimum:0},latex:tex}}
};
definitions.right={name:'wps_mathtype_insert_right',description:'Legacy fixed labels only when explicitly requested. For standalone formulas use wps_mathtype_native. Insert a centered editable MathType equation on a dedicated paragraph with a fixed right-aligned label, e.g. (4-1). Supply a bare unique marker, or the same label already after a tab. No automatic sequence.',properties:{...definitions.insert.properties,number:{type:'string',description:'Equation label, e.g. (4-1)'}}};
const id={type:'string',pattern:'^[A-Za-z][A-Za-z0-9_]{0,29}$'};
const marker=definitions.insert.properties.marker;
const specs={
 inline:{marker,latex:tex},
 bind:{id,shape_index:definitions.replace.properties.shape_index,expected_start:definitions.replace.properties.expected_start},
 chapter:{marker,chapter:{type:'integer',minimum:1,maximum:9999}},insert:{marker,id,latex:tex},before:{before_id:id,id,latex:tex},ref:{marker,id},delete:{id},retarget:{from:id,id}};
definitions.native={name:'wps_mathtype_native',description:'Default for standalone thesis formulas. Use wps_mathtype_insert for inline prose symbols. MathType native right-numbered equations with chapter breaks and linked REF fields. Use chapter at a dedicated [[MT:tag]] marker, insert at another, ref at an inline marker. before inserts ahead of an existing id. retarget references from old id to id before deleting. Use inline for prose symbols in the same batch. Use bind first to name an existing native equation by shape_index and expected_start from list. Empty operations refresh. New DOCX only.',properties:{input_path:file,output_path:file,operations:{type:'array',maxItems:60,items:{oneOf:Object.entries(specs).map(([kind,p])=>({type:'object',properties:{kind:{type:'string',enum:[kind]},...p},required:['kind',...Object.keys(p)],additionalProperties:false}))}}}};
function validateTex(args){
   if(typeof args.latex!=='string'||!/^[\x20-\x7e]{1,2048}$/.test(args.latex)||!args.latex.trim()||args.latex.includes('$')||/\\(?:input|include|write|openout|read|usepackage|catcode|csname|def|newcommand)\b/i.test(args.latex))throw Error('Use a single compatible ASCII TeX expression without delimiters or file/macro commands.');
}
function nativeArgs(args){
 if(!Array.isArray(args.operations)||args.operations.length>60)throw Error('Expected up to 60 operations');
 for(const op of args.operations){
  if(!op||typeof op.kind!=='string'||!Object.hasOwn(specs,op.kind)||Object.keys(op).length!==1+Object.keys(specs[op.kind]).length)throw Error('Unexpected operation');
  for(const [k,p] of Object.entries(specs[op.kind])){
   if(k==='latex')validateTex(op);
   else if(k==='shape_index'||k==='expected_start'){
    if(!Number.isSafeInteger(op[k])||op[k]<p.minimum)throw Error('Invalid '+k);
   }
   else if(k==='chapter'){if(!Number.isSafeInteger(op[k])||op[k]<1||op[k]>9999)throw Error('Invalid chapter');}
   else if(typeof op[k]!=='string'||!new RegExp(p.pattern).test(op[k]))throw Error('Invalid '+k);
  }
  if(op.kind==='before')op.kind='insert';
 }
}
const server = new Server({name:'mathtype-wps',version:'2.1.0'},{capabilities:{tools:{}}});
server.setRequestHandler(ListToolsRequestSchema,async()=>({tools:Object.values(definitions).map(({properties,...tool})=>({...tool,inputSchema:{type:'object',properties,required:Object.keys(properties),additionalProperties:false}}))}));
function checkFile(x){
 if(typeof x!=='string'||!/^[a-z]:[\\/][^:*?"<>|\r\n]+\.docx$/i.test(x)||/[\x00-\x1f]/.test(x))throw Error('An absolute local-drive .docx path is required.');
 return path.resolve(x);
}
function run(action,args){
 return new Promise((resolve,reject)=>{
 const ps=path.join(process.env.SystemRoot||'C:\\Windows','System32','WindowsPowerShell','v1.0','powershell.exe');
 const child=spawn(ps,['-NoProfile','-NonInteractive','-STA','-ExecutionPolicy','Bypass','-File',path.join(__dirname,action==='native'?'native.ps1':'bridge.ps1'),'-Action',action],{windowsHide:true,stdio:['pipe','pipe','pipe']});
 let stdout='',stderr=''; const deadline=action==='native'?Math.min(900000,120000+args.operations.length*15000):120000;
 let timedOut=false;
 const timer=setTimeout(()=>{timedOut=true;child.kill()},deadline);
 child.stdout.setEncoding('utf8').on('data',x=>stdout+=x);
 child.stderr.setEncoding('utf8').on('data',x=>stderr+=x);
 child.stdin.on('error',()=>{});child.stdin.end(JSON.stringify(args),'utf8');
 child.once('error',e=>{clearTimeout(timer);reject(e)});
 child.once('close',code=>{
  clearTimeout(timer); if(timedOut){reject(Error('MathType bridge timed out. Use a smaller batch and check that WPS is responsive.'));return}
  if(code!==0){reject(Error(stderr.trim()||'WPS or MathType timed out or stopped.'));return}
  try{resolve(JSON.parse(stdout.trim()))}catch{reject(Error('No verified JSON result from WPS bridge.'))}
 });
 });
}
let busy=false;
server.setRequestHandler(CallToolRequestSchema, async ({params})=>{
 if(busy)return {isError:true,content:[{type:'text',text:'MathType is busy; retry after the current call.'}]};
 busy=true;let created=null;
 try{
  const action=Object.keys(definitions).find(k=>definitions[k].name===params.name);
  if(!action) throw Error('Unknown tool.');
  const args={...params.arguments};const expected=Object.keys(definitions[action].properties);
  if(Object.keys(args).length!==expected.length||!expected.every(k=>Object.hasOwn(args,k)))throw Error('Arguments do not match the tool schema.');
  args.input_path=checkFile(args.input_path);
  if(!fs.statSync(args.input_path).isFile())throw Error('Source must be a local file.');
  if(action!=='list'){
   if(action==='right'&&(typeof args.number!=='string'||!/^\(\d{1,4}(?:[.-]\d{1,4}){0,3}\)$/.test(args.number)))throw Error('Expected (4-1) or similar label.');
   args.output_path=checkFile(args.output_path);
   if(action==='native')nativeArgs(args);else validateTex(args);
   if(['right','insert'].includes(action)&&(typeof args.marker!=='string'||!/^\[\[MT:[A-Za-z0-9_-]{1,64}\]\]$/.test(args.marker)))throw Error('A dedicated [[MT:tag]] marker is required.');
   if(action==='replace'&&(!Number.isSafeInteger(args.shape_index)||args.shape_index<1||!Number.isSafeInteger(args.expected_start)||args.expected_start<0))throw Error('Invalid index or offset.');
   fs.copyFileSync(args.input_path,args.output_path,fs.constants.COPYFILE_EXCL);
   created=args.output_path;
  }
  const result=await run(action,args);
  return {content:[{type:'text',text:JSON.stringify(result)}]};
 }catch(e){
  if(created){try{fs.unlinkSync(created)}catch{e.message+=' The unsuccessful output copy could not be removed: '+created}}
  return {isError:true,content:[{type:'text',text:e.message}]};
 }finally{busy=false}
});
server.connect(new StdioServerTransport()).catch(err=>{console.error(err);process.exitCode=1});
