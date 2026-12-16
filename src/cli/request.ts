import type { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { MAX_WAIT_SECONDS } from '../constants.js';

/** Apply CLI request budgets independently of the remote service timeouts. */
export function callCliTool(client: Client, name: string, args: Record<string, unknown>) {
  // Waiting also performs initial/final reads and may refresh authentication.
  // Downloads use the largest supported timer; their transport enforces a
  // thirty-second inactivity timeout while bytes continue to arrive.
  const timeout = name === 'teams_download_file' ? 2_147_483_647
    : name === 'teams_wait_for_reply' ? MAX_WAIT_SECONDS * 1000 + 5 * 60 * 1000
    : name === 'teams_login' ? 6 * 60 * 1000
    : undefined;
  return client.callTool({ name, arguments: args }, undefined, { timeout });
}