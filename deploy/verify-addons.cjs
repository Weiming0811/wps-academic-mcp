'use strict';
const path = require('node:path');
const assert = require('node:assert/strict');
const {spawnSync} = require('node:child_process');
const root = path.resolve(process.argv[2]);
const {Client} = require(path.join(root, 'node_modules/@modelcontextprotocol/sdk/dist/cjs/client/index.js'));
const {StdioClientTransport} = require(path.join(root, 'node_modules/@modelcontextprotocol/sdk/dist/cjs/client/stdio.js'));
const addons = path.join(root, 'addons');

async function smoke(name, command, args, expected) {
  const client = new Client({ name: 'installer-smoke', version: '1.0' });
  try {
    await client.connect(new StdioClientTransport({ command, args, env: process.env }));
    const result = await client.listTools({}, {timeout: 15000});
    assert.equal(result.tools.length, expected, name + ' tool count');
    console.log(name, expected, 'tools OK');
  } finally {
    await client.close();
  }
}

async function main() {
  await smoke('wps-office', process.execPath, [path.join(addons, 'wps-office/dist/index.js')], 250);
  await smoke('origin-pro', path.join(root, 'runtime/python/python.exe'),
    ['-I', '-B', path.join(addons, 'origin/run.py')], 23);
  const matlab = path.join(addons, 'matlab/matlab-mcp-server-windows-x64.exe');
  const help = spawnSync(matlab, ['--help'], {encoding: 'utf8', timeout: 10000, windowsHide: true});
  assert.equal(help.status, 0, 'MATLAB MCP launcher: ' + (help.error || help.stderr || ''));
  assert.match((help.stdout || '') + (help.stderr || ''), /initialize-matlab-on-startup/);
  console.log('matlab connector CLI OK (MATLAB not started)');
}
main().catch(err => {console.error(err);process.exitCode=1});
