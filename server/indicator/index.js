// Desktop corner indicator (Windows only). Spawns indicator.ps1 hidden and
// feeds it the activity state as JSON lines on stdin. Fully best-effort: any
// failure here is logged and ignored; it can never affect answering.
import path from 'node:path';
import { spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const SCRIPT = path.join(path.dirname(fileURLToPath(import.meta.url)), 'indicator.ps1');
const MAX_RESTARTS = 3;

/**
 * @param {object} args
 * @param {import('../activity.js').Activity} args.activity
 * @param {{indicator:boolean}} args.config
 * @param {Console} [args.log]
 * @returns {{stop: () => void} | null}
 */
export function startIndicator({ activity, config, log = console }) {
  if (process.platform !== 'win32') return null;
  if (!config.indicator) {
    log.info('[indicator] disabled (INDICATOR=0)');
    return null;
  }

  let child = null;
  let restarts = 0;
  let stopped = false;

  const send = (obj) => {
    if (!child || !child.stdin || child.stdin.destroyed || !child.stdin.writable) return;
    try {
      child.stdin.write(`${JSON.stringify(obj)}\n`);
    } catch {
      /* ignore: indicator is best-effort */
    }
  };

  const launch = () => {
    try {
      child = spawn(
        'powershell.exe',
        ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-WindowStyle', 'Hidden', '-STA', '-File', SCRIPT, '-ParentPid', String(process.pid)],
        { stdio: ['pipe', 'ignore', 'pipe'], windowsHide: true },
      );
    } catch (err) {
      log.warn(`[indicator] could not start: ${err.message}`);
      child = null;
      return;
    }
    let errText = '';
    child.stderr.on('data', (d) => {
      if (errText.length < 2000) errText += d;
    });
    child.stdin.on('error', () => {});
    child.on('error', (err) => log.warn(`[indicator] error: ${err.message}`));
    child.on('exit', (code) => {
      child = null;
      if (stopped) return;
      log.warn(`[indicator] exited (code ${code})${errText ? `: ${errText.trim().split('\n').slice(0, 3).join(' | ')}` : ''}`);
      if (restarts < MAX_RESTARTS) {
        restarts += 1;
        setTimeout(() => {
          if (!stopped) {
            launch();
            send({ inFlight: activity.inFlight, failure: null });
          }
        }, 1000 * restarts).unref();
      }
    });
  };

  launch();
  const onChange = () => send({ inFlight: activity.inFlight, failure: null });
  const onFailure = (e) => send({ inFlight: activity.inFlight, failure: e?.message || 'Something went wrong.' });
  activity.on('start', onChange);
  activity.on('success', onChange);
  activity.on('failure', onFailure);
  log.info('[indicator] started (bottom-right corner; INDICATOR=0 to disable)');

  const stop = () => {
    stopped = true;
    activity.off('start', onChange);
    activity.off('success', onChange);
    activity.off('failure', onFailure);
    try {
      child?.stdin?.end();
    } catch {
      /* ignore */
    }
    const c = child;
    if (c) setTimeout(() => c.kill(), 1500).unref();
  };
  process.once('exit', () => {
    try {
      child?.kill();
    } catch {
      /* ignore */
    }
  });
  return { stop };
}
