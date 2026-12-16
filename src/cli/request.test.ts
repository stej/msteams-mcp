import { afterEach, expect, it, vi } from 'vitest';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { Server } from '@modelcontextprotocol/sdk/server/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { CallToolRequestSchema } from '@modelcontextprotocol/sdk/types.js';
import { callCliTool } from './request.js';

afterEach(() => vi.useRealTimers());

async function slowTool(name: string, elapsed: number, args: Record<string, unknown> = {}) {
  const server = new Server({ name: 'synthetic', version: '1' }, { capabilities: { tools: {} } });
  server.setRequestHandler(CallToolRequestSchema, async () => {
    await new Promise(resolve => setTimeout(resolve, elapsed));
    return { content: [{ type: 'text', text: '{"success":true}' }] };
  });
  const client = new Client({ name: 'synthetic-cli', version: '1' });
  const [a, b] = InMemoryTransport.createLinkedPair();
  await server.connect(b);
  await client.connect(a);
  vi.useFakeTimers();
  try {
    const result = callCliTool(client, name, args);
    const observed = result.then(value => ({ value }), error => ({ error }));
    await vi.advanceTimersByTimeAsync(elapsed);
    const outcome = await observed;
    expect(outcome).toHaveProperty('value');
    if ('value' in outcome) expect(outcome.value).toMatchObject({ content: [{ text: '{"success":true}' }] });
  } finally {
    await client.close();
    await server.close();
  }
}

it('retains the login budget for a two-minute sign-in', async () => {
  await slowTool('teams_login', 120000);
});
it('allows the default wait plus its initial conversation read', async () => {
  await slowTool('teams_wait_for_reply', 75000);
});
it('allows the maximum wait plus network work', async () => {
  await slowTool('teams_wait_for_reply', 130000, { maxWaitSeconds: 110 });
});
it('allows an active file download to exceed sixty seconds', async () => {
  await slowTool('teams_download_file', 180000);
});