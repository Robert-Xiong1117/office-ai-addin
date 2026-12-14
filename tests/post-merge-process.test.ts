// @vitest-environment node
import { spawn } from 'node:child_process';
import { once } from 'node:events';
import { expect, it } from 'vitest';
import { stopChildren } from '../scripts/word-launch';

it('reaps a child that already received SIGTERM but ignored it', async () => {
  const child = spawn(process.execPath, ['-e', 'process.on("SIGTERM",()=>{}); console.log("ready"); setInterval(()=>{},1000)'], { stdio: ['ignore', 'pipe', 'pipe'] });
  try {
    await once(child.stdout!, 'data');
    child.kill('SIGTERM');
    await stopChildren([child], 20);
    expect(child.signalCode).toBe('SIGKILL');
  } finally { if (child.exitCode === null && child.signalCode === null) child.kill('SIGKILL'); }
});
