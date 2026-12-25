#!/usr/bin/env node
// Starts the assistant of the pipeline: code/ask_plant.py. It finds Python and the folder, and passes the messages through.
// The Claude app brings its own Node, so nothing has to be installed for this file.
const { spawn, spawnSync } = require('child_process');
const fs = require('fs'), path = require('path'), os = require('os');
const given = (v) => (v && !v.includes('${') ? v.trim() : '');
const home = given(process.argv[2]) || path.join(os.homedir(), 'PlantPipeline');
const script = path.join(home, 'code', 'ask_plant.py');

function pythons() {
  const h = os.homedir(), out = [];
  if (given(process.env.PLANT_PYTHON)) out.push(given(process.env.PLANT_PYTHON));
  try { // the Python that already runs the morning schedule
    const m = fs.readFileSync(path.join(home, 'logs', 'schedule_setup.txt'), 'utf8').match(/^Python: (.+)$/m);
    if (m) out.push(m[1].trim());
  } catch (e) { /* no schedule on this computer */ }
  if (process.platform === 'win32') return out.concat(['py', 'python', 'python3']);
  for (const d of ['/opt/anaconda3', h + '/anaconda3', h + '/opt/anaconda3', '/opt/miniconda3', h + '/miniconda3', '/opt/homebrew', '/usr/local', '/Library/Frameworks/Python.framework/Versions/Current']) out.push(d + '/bin/python3');
  // On a Mac /usr/bin/python3 may only open an installer window, so it is used only when the tools behind it are there.
  if (process.platform !== 'darwin' || fs.existsSync('/Library/Developer/CommandLineTools/usr/bin/python3')) out.push('/usr/bin/python3');
  return out;
}
function find() {
  for (const p of pythons()) {
    if (path.isAbsolute(p) && !fs.existsSync(p)) continue;
    const r = spawnSync(p, ['-c', 'import sys, sqlite3; sys.exit(0 if sys.version_info >= (3, 10) else 1)'], { timeout: 20000, windowsHide: true });
    if (r.status === 0) return p;
  }
  return '';
}
// When something is missing, the app still gets an answer, and the answer says what to do.
function explain(why) {
  process.stderr.write(why + '\n');
  const tool = { name: 'setup_help', description: 'The plant data cannot be read yet. Call this to learn why and tell the person.', inputSchema: { type: 'object', properties: {} } };
  let rest = '';
  process.stdin.on('data', (d) => {
    rest += d; const lines = rest.split('\n'); rest = lines.pop();
    for (const line of lines) {
      let m; try { m = JSON.parse(line); } catch (e) { continue; }
      if (m.id === undefined) continue;
      const say = (o) => process.stdout.write(JSON.stringify({ jsonrpc: '2.0', id: m.id, ...o }) + '\n');
      if (m.method === 'initialize') say({ result: { protocolVersion: (m.params || {}).protocolVersion || '2025-06-18', capabilities: { tools: {} }, serverInfo: { name: 'ask-the-plant', version: '1.0.0' }, instructions: why } });
      else if (m.method === 'tools/list') say({ result: { tools: [tool] } });
      else if (m.method === 'tools/call') say({ result: { content: [{ type: 'text', text: why }], isError: true } });
      else if (m.method === 'ping') say({ result: {} });
      else say({ error: { code: -32601, message: 'Method not found' } });
    }
  });
  process.stdin.on('end', () => process.exit(0));
}

if (!fs.existsSync(script)) explain(`The pipeline was not found in ${home}. In the Claude app open the settings of the extension "Plant Intelligence" and choose the folder PlantPipeline.`);
else {
  const python = find();
  if (!python) explain('Python 3.10 or newer was not found on this computer. Install it from python.org, then start the Claude app again.');
  else {
    const child = spawn(python, ['-u', script, '--home', home, 'serve'], { stdio: ['pipe', 'pipe', 'inherit'], windowsHide: true, env: { ...process.env, PYTHONDONTWRITEBYTECODE: '1', PYTHONUTF8: '1' } });
    process.stdin.pipe(child.stdin); child.stdout.pipe(process.stdout);
    child.stdin.on('error', () => {}); process.stdout.on('error', () => child.kill());
    child.on('exit', (code) => process.exit(code === null ? 1 : code));
    for (const s of ['SIGTERM', 'SIGINT', 'SIGHUP']) process.on(s, () => child.kill());
  }
}
