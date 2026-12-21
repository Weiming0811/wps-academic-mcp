'use strict';
const {Server}=require('@modelcontextprotocol/sdk/server/index.js');
const {StdioServerTransport}=require('@modelcontextprotocol/sdk/server/stdio.js');
const {ListToolsRequestSchema,CallToolRequestSchema}=require('@modelcontextprotocol/sdk/types.js');
const {execFile}=require('node:child_process');
const path=require('node:path');
const server=new Server({name:'endnote-wps',version:'2.3.1'},{capabilities:{tools:{}}});
const string={type:'string',minLength:1,maxLength:600},int={type:'integer',minimum:1};
const input={input_path:string},lib={library_path:{...string,description:'Local .enl file. Reads its .Data/sdb/sdb.eni read-only.'}};
const edit={...input,...lib,output_path:{...string,description:'New local .docx, never overwritten.'}};
const target={citation_index:{...int,description:'1-based occurrence in main document'},expected_record_id:int};
const defs={
 list_citations:['Inspect saved DOCX fields, bibliography and temporary citations.',input],
 search:['Search active local records by author, title, year, DOI or #number.',{...lib,query:string}],
 insert:['Replace one unique [[EN:tag]] in a single text run with a native EndNote 21 journal citation.',{...edit,marker:{...string,pattern:'^\\[\\[EN:[A-Za-z0-9_-]{1,64}\\]\\]$'},record_id:int}],
 replace:['Replace a single unmodified journal citation after checking library and record identity.',{...edit,...target,record_id:int}],
 delete:['Remove one verified citation and renumber the rest in a new copy.',{...edit,...target}],
 update:['Refresh journal metadata from the local library, renumber and rebuild a numeric bibliography. Runs EndNote 21 GBT7714 中文 and WPS language correction.',edit],
 validate:['Check grouped and single main-text citations against the library, display numbering, bibliography full page ranges, and Chinese/English author abbreviations.',{...input,...lib}]
};
const ids={type:'array',items:int,minItems:1,maxItems:60,uniqueItems:true};
const grouped={...edit,citation_index:int,expected_record_ids:ids};
defs.insert_group=['Insert one grouped citation in place of [[EN:tag]]. EndNote 21 native GBT7714 中文 refresh.',{...edit,marker:defs.insert[1].marker,record_ids:ids}];
defs.replace_group=['Replace a whole citation group by its ordered record IDs. Can add or remove members.',{...grouped,record_ids:ids}];
defs.delete_group=['Remove a verified group and refresh remaining references.',grouped];
const tools=Object.entries(defs).map(([key,[description,properties]])=>({name:'wps_endnote_'+key,description:description+(properties.output_path?' WPS normalizes author abbreviations, full page ranges and continuation pages, journal ampersands and verified issue metadata after refresh.':''),inputSchema:{type:'object',properties,additionalProperties:false,required:Object.keys(properties)},annotations:{readOnlyHint:!properties.output_path,destructiveHint:false,openWorldHint:false}}));
server.setRequestHandler(ListToolsRequestSchema,async()=>({tools}));
server.setRequestHandler(CallToolRequestSchema,async({params})=>{
 const tool=tools.find(t=>t.name===params.name),a=params.arguments||{};
 if(!tool||Object.keys(a).length!==tool.inputSchema.required.length||!Object.entries(tool.inputSchema.properties).every(([k,p])=>p.type==='array'?Array.isArray(a[k])&&a[k].length>0&&a[k].length<=60&&new Set(a[k]).size===a[k].length&&a[k].every(v=>Number.isSafeInteger(v)&&v>0):p.type==='integer'?Number.isSafeInteger(a[k])&&a[k]>0:typeof a[k]==='string'&&a[k].trim()&&a[k].length<=600&&(!p.pattern||new RegExp(p.pattern).test(a[k]))))throw new Error('Invalid tool arguments');
 return new Promise(resolve=>{
 const proc=execFile(process.env.ENDNOTE_PYTHON || 'python.exe',['-I','-B','-X','utf8',path.join(__dirname,'edit.py'),tool.name.slice('wps_endnote_'.length)],{windowsHide:true,timeout:275000,maxBuffer:4*1024*1024,encoding:'utf8'},(err,out,msg)=>resolve({isError:!!err,content:[{type:'text',text:(err?msg||err.message:out).trim()}]}));
 proc.stdin.on('error',()=>{});proc.stdin.end(JSON.stringify(a));
 });
});
server.connect(new StdioServerTransport()).catch(e=>{console.error(e);process.exitCode=1});
