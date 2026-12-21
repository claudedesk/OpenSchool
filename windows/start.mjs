// Starts OpenSchool on Windows: the database, Ollama when it is used, then the app.
// "--ollama-only" just makes sure Ollama is running (used by setup).
import { spawn } from 'node:child_process';
import { existsSync, readFileSync } from 'node:fs';
import net from 'node:net';
import path from 'node:path';
import { setTimeout as sleep } from 'node:timers/promises';

const root = path.join(import.meta.dirname, '..');
const APP_PORT = Number(process.env.OPENSCHOOL_PORT || 3000);
const APP_URL = `http://127.0.0.1:${APP_PORT}`;
const OLLAMA_URL = 'http://127.0.0.1:11434/api/version';

function fail(message) {
  console.error(`\n${message}`);
  process.exit(1);
}

async function answers(url) {
  try {
    return (await fetch(url, { signal: AbortSignal.timeout(5000) })).ok;
  } catch {
    return false;
  }
}

function portOpen(port) {
  return new Promise((resolve) => {
    const socket = net.connect(port, '127.0.0.1');
    socket.once('connect', () => {
      socket.destroy();
      resolve(true);
    });
    socket.once('error', () => resolve(false));
  });
}

async function startOllama() {
  if (await answers(OLLAMA_URL)) return true;
  const installed = path.join(process.env.LOCALAPPDATA ?? '', 'Programs', 'Ollama', 'ollama.exe');
  const child = spawn(existsSync(installed) ? installed : 'ollama', ['serve'], {
    detached: true,
    stdio: 'ignore',
    windowsHide: true,
  });
  child.on('error', () => {});
  child.unref();
  for (let i = 0; i < 30; i++) {
    if (await answers(OLLAMA_URL)) return true;
    await sleep(1000);
  }
  return false;
}

if (process.argv.includes('--ollama-only')) process.exit((await startOllama()) ? 0 : 1);

const envFile = path.join(root, '.env.local');
if (!existsSync(envFile) || !existsSync(path.join(root, '.next', 'BUILD_ID'))) {
  fail('OpenSchool is not set up yet. Double-click "Setup OpenSchool" first.');
}
if (await portOpen(APP_PORT)) {
  if (await answers(`${APP_URL}/api/health`)) {
    console.log(`OpenSchool is already running at ${APP_URL}`);
    openBrowser();
    process.exit(0);
  }
  fail(`Another program is using port ${APP_PORT}. Close it, then start OpenSchool again.`);
}

const databaseUrl = readFileSync(envFile, 'utf8').match(/^DATABASE_URL=(\S+)/m)?.[1];
if (!databaseUrl) fail('DATABASE_URL is missing from .env.local.');
const db = new URL(databaseUrl);
const dbName = db.pathname.slice(1);
const databaseDir = path.join(root, 'data', 'windows-db');

console.log('Starting the database...');
const { default: EmbeddedPostgres } = await import('embedded-postgres');
const pg = new EmbeddedPostgres({
  databaseDir,
  user: db.username,
  password: db.password,
  port: Number(db.port),
  persistent: true,
  initdbFlags: ['--encoding=UTF8', '--locale=C'],
  postgresFlags: ['-c', 'listen_addresses=127.0.0.1'],
  onLog: () => {},
  onError: () => {},
});
let ownsDatabase = false;
try {
  if (!(await portOpen(Number(db.port)))) {
    if (!existsSync(path.join(databaseDir, 'PG_VERSION'))) await pg.initialise();
    await pg.start();
    ownsDatabase = true;
  }
  const client = pg.getPgClient('postgres', '127.0.0.1');
  await client.connect();
  const found = await client.query('select 1 from pg_database where datname = $1', [dbName]);
  if (!found.rowCount) await client.query(`create database ${client.escapeIdentifier(dbName)}`);
  await client.end();
} catch (error) {
  if (ownsDatabase) await pg.stop().catch(() => {});
  fail(
    `The database could not start. ${error?.message ?? ''}\nRestart the computer and try again.`,
  );
}

const modelFile = path.join(root, 'openmaic.yml');
if (existsSync(modelFile) && /preset:\s*ollama/.test(readFileSync(modelFile, 'utf8'))) {
  console.log('Starting the local AI...');
  if (!(await startOllama())) {
    console.log('Ollama is not running, so lessons cannot be created until it is started.');
  }
}

console.log('Starting OpenSchool...');
const next = path.join(root, 'node_modules', 'next', 'dist', 'bin', 'next');
const app = spawn(
  process.execPath,
  [next, 'start', '--hostname', '127.0.0.1', '--port', String(APP_PORT)],
  { cwd: root, stdio: ['ignore', 'inherit', 'inherit'] },
);

let stopping = false;
async function stop(code) {
  if (stopping) return;
  stopping = true;
  app.kill();
  if (ownsDatabase) await pg.stop().catch(() => {});
  process.exit(code);
}
for (const signal of ['SIGINT', 'SIGTERM', 'SIGHUP', 'SIGBREAK']) process.on(signal, () => stop(0));
app.on('exit', (code) => stop(code ?? 1));

for (let i = 0; i < 120 && !stopping; i++) {
  if (await answers(`${APP_URL}/api/health`)) {
    console.log(`\nOpenSchool is running at ${APP_URL}`);
    console.log('Keep this window open. Close it to stop OpenSchool.');
    openBrowser();
    break;
  }
  await sleep(1000);
}

function openBrowser() {
  if (process.env.OPENSCHOOL_NO_BROWSER) return;
  spawn('explorer.exe', [APP_URL], { detached: true, stdio: 'ignore' }).unref();
}
