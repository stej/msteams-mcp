import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { existsSync } from 'node:fs';
import { mkdtemp, rm, rmdir } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import type { CallToolResult } from '@modelcontextprotocol/sdk/types.js';

const fixture = vi.hoisted(() => ({
  conversationId: '19:example-team@thread.skype',
  ownMri: '8:orgid:aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa',
  skypeToken: 'SYNTHETIC_SKYPE_SECRET', authToken: 'SYNTHETIC_AUTH_SECRET', csaToken: 'SYNTHETIC_CSA_SECRET',
}));
vi.mock('./auth/token-extractor.js', async importOriginal => ({
  ...await importOriginal<typeof import('./auth/token-extractor.js')>(),
  getUserDisplayName: () => 'Test User',
}));
vi.mock('./utils/auth-guards.js', () => ({
  requireMessageAuth: () => ({ ok: true, value: { skypeToken: fixture.skypeToken } }),
  requireMessageAuthWithConfig: () => ({ ok: true, value: {
    auth: { skypeToken: fixture.skypeToken, authToken: fixture.authToken, userMri: fixture.ownMri },
    region: 'emea', baseUrl: 'https://teams.microsoft.com',
  } }),
  requireGraphTokenAsync: async () => ({ ok: true, value: 'synthetic-graph' }),
  requireSkypeSpacesAuth: () => ({ ok: true, value: { skypeToken: fixture.skypeToken, spacesToken: 'synthetic' } }),
  getRegionConfig: () => ({ regionPartition: 'emea', hasPartition: false, teamsBaseUrl: 'https://teams.microsoft.com' }),
  requireCsaAuth: () => ({ ok: true, value: {
    auth: { skypeToken: fixture.skypeToken, authToken: fixture.authToken, userMri: fixture.ownMri }, csaToken: fixture.csaToken,
  } }),
  getApiConfig: () => ({ region: 'emea', csaRegion: 'emea', baseUrl: 'https://teams.microsoft.com' }),
  requireSubstrateTokenAsync: async () => ({ ok: true, value: 'SYNTHETIC_SUBSTRATE_SECRET' }),
  getTenantId: () => 'example-tenant',
  getTeamsBaseUrl: () => 'https://teams.microsoft.com',
}));
import { getTool } from './tools/registry.js';
import * as guards from './utils/auth-guards.js';
import * as downloadPolicy from './security/download-policy.js';
import * as refresh from './auth/token-refresh.js';
import * as tokens from './auth/token-extractor.js';
import { createServer } from './server.js';

const rootId = '1794229307274';
const replyId = '1794290417473';
const properties = { productThreadType: 'TeamsTeam', threadType: 'space', spaceThreadTopic: 'Example team', groupId: 'example-group' };
const messages = [
  { id: replyId, rootMessageId: rootId, messagetype: 'RichText/Html', content: '<p>Reply</p>', originalarrivaltime: '2026-11-10T06:00:17.473Z' },
  { id: rootId, messagetype: 'RichText/Html', content: '<p>Original post</p>', originalarrivaltime: '2026-11-09T13:01:47.274Z' },
];
const teamResponse = { teams: [{
  id: fixture.conversationId, displayName: 'Example team', channels: [{
    id: fixture.conversationId, displayName: 'Announcements', groupId: 'example-group', channelType: 0,
  }],
}] };
let client: Client;
let server: Awaited<ReturnType<typeof createServer>>;
let refuseCsa = false;
let scopedSearchThread = false;
let omitCsaGroup = false;
let metadataProperties: Record<string, unknown> = properties;
let activityThreadReference = false;
let activitySystemClump = false;
let refuseSourceMessage = false;
let refuseConversationMetadata = false;
const requests: Array<{ path: string; method: string; redirect?: RequestRedirect }> = [];

function json(body: unknown, status = 200) {
  return new Response(JSON.stringify(body), { status, headers: { 'Content-Type': 'application/json' } });
}

beforeEach(async () => {
  vi.stubEnv('MSTEAMS_ACCESS_MODE', 'readOnly');
  requests.length = 0;
  refuseCsa = false;
  scopedSearchThread = false;
  omitCsaGroup = false;
  metadataProperties = properties;
  activityThreadReference = false;
  activitySystemClump = false;
  refuseSourceMessage = false;
  refuseConversationMetadata = false;
  fixture.conversationId = '19:example-team@thread.skype';
  vi.stubGlobal('fetch', vi.fn(async (input: string | URL | Request, options?: RequestInit) => {
    const url = new URL(String(input));
    const path = decodeURIComponent(url.pathname);
    requests.push({ path, method: options?.method ?? 'GET', redirect: options?.redirect });
    if (url.hostname === 'substrate.office.com') return json({ EntitySets: [{ ResultSets: [{ Total: 1, Results: [{
      Id: 'example-search-result', HitHighlightedSummary: 'A reply in a channel thread',
      Source: {
        ClientThreadId: fixture.conversationId + (scopedSearchThread ? `;messageid=${rootId}` : ''),
        ClientConversationId: `${fixture.conversationId};messageid=${rootId}`,
        DateTimeReceived: '2026-11-10T06:00:17.473Z',
      },
    }] }] }] });
    if (path.endsWith('/teams/users/me')) {
      const response = structuredClone(teamResponse);
      if (omitCsaGroup) response.teams[0].channels[0].groupId = '';
      return refuseCsa ? json({}, 403) : json(response);
    }
    if (path.endsWith('/conversations')) return json({ conversations: [{ id: fixture.conversationId, threadProperties: properties, lastMessage: messages[0] }] });
    if (path.endsWith(`/messages/${replyId}`)) return refuseSourceMessage ? json({}, 403) : json(messages[0]);
    if (path.includes('/48:saved/messages')) return json({ messages: [{
      id: '1794290888888', messagetype: 'RichText/Html', content: '<p>Reply</p>', originalarrivaltime: messages[0].originalarrivaltime,
      clumpId: fixture.conversationId, secondaryReferenceId: `T_${fixture.conversationId}_M_${replyId}`,
    }] });
    if (path.includes('/48:threads/messages')) return json({ messages: [{
      ...messages[1], clumpId: fixture.conversationId, secondaryReferenceId: `T_${fixture.conversationId}_P_${rootId}_Threads`,
    }] });
    if (path.includes('/48:notifications/messages')) return json({ messages: [{
      id: '1794290999999', messagetype: 'RichText/Html', content: '<p>Reply</p>', originalarrivaltime: messages[0].originalarrivaltime, conversationid: '48:notifications',
      clumpId: activitySystemClump ? 'nr:system:clump:Mentions' : fixture.conversationId,
      secondaryReferenceId: activityThreadReference ? `T_${fixture.conversationId}_P_${rootId}_Threads` : `T_${fixture.conversationId}_M_${replyId}`,
    }] });
    if (path.endsWith('/messages')) return json({ messages });
    if (path.endsWith(`/conversations/${fixture.conversationId}`)) return refuseConversationMetadata ? json({}, 403) : json({ id: fixture.conversationId, threadProperties: metadataProperties });
    return json({}, 404);
  }));
  server = await createServer();
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  await server.connect(serverTransport);
  client = new Client({ name: 'channel-contract-test', version: '1.0.0' });
  await client.connect(clientTransport);
});
afterEach(async () => {
  await client?.close();
  await server?.close();
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  vi.unstubAllEnvs();
});

async function call(name: string, args: Record<string, unknown>) {
  const result = await client.callTool({ name, arguments: args }) as CallToolResult;
  const content = result.content.find(part => part.type === 'text');
  if (!content || content.type !== 'text') throw new Error('Missing tool payload');
  return JSON.parse(content.text);
}

function assertChannelLink(link: string, messageId: string, parentMessageId: string) {
  const url = new URL(link);
  expect(decodeURIComponent(url.pathname)).toBe(`/l/message/${fixture.conversationId}/${messageId}`);
  expect(url.searchParams.get('context')).toBeNull();
  expect(url.searchParams.get('groupId')).toBe('example-group');
  expect(url.searchParams.get('tenantId')).toBe('example-tenant');
  expect(url.searchParams.get('parentMessageId')).toBe(parentMessageId);
  expect(url.searchParams.get('teamName')).toBe('Example team');
  expect(url.searchParams.get('channelName')).toBe('Announcements');
}

describe('channel metadata over the registered read-only MCP handlers and HTTP client', () => {
  it('returns channel location in the chat list through the actual protocol', async () => {
    const result = await call('teams_list_chats', { limit: 10 });
    expect(result).toMatchObject({ success: true, conversations: [{
      chatType: 'channel', topic: 'Announcements', teamName: 'Example team', channelName: 'Announcements', teamId: 'example-group',
    }] });
    expect(requests.every(request => request.method === 'GET' && request.redirect === 'error')).toBe(true);
    expect(JSON.stringify(result)).not.toContain('SYNTHETIC_');
  });

  it('returns team/channel names and distinct links for the post and reply', async () => {
    const result = await call('teams_get_thread', { conversationId: fixture.conversationId, limit: 3, markRead: false });
    expect(result).toMatchObject({ success: true, teamName: 'Example team', channelName: 'Announcements', teamId: 'example-group' });
    for (const message of result.messages) expect(message).toMatchObject({ teamName: 'Example team', channelName: 'Announcements', teamId: 'example-group' });
    assertChannelLink(result.messages.find((message: { id: string }) => message.id === replyId).messageLink, replyId, rootId);
    assertChannelLink(result.messages.find((message: { id: string }) => message.id === rootId).messageLink, rootId, rootId);
    expect(requests.every(request => request.method === 'GET')).toBe(true);
  });

  it('returns the same location and reply link for a single-message read', async () => {
    const result = await call('teams_get_message', { conversationId: fixture.conversationId, messageId: replyId });
    expect(result).toMatchObject({ success: true, teamName: 'Example team', channelName: 'Announcements', teamId: 'example-group', threadRootId: rootId });
    assertChannelLink(result.messageLink, replyId, rootId);
  });

  it('reads only the requested thread when given its generated reply link', async () => {
    const first = await call('teams_get_thread', { conversationId: fixture.conversationId, limit: 3, markRead: false });
    const link = first.messages.find((message: { id: string }) => message.id === replyId).messageLink;
    requests.length = 0;
    expect(await call('teams_get_thread', { fromUrl: link, limit: 3, markRead: false })).toMatchObject({ success: true });
    expect(requests.some(request => request.path.includes(`;messageid=${rootId}/messages`))).toBe(true);
    expect(requests.every(request => request.method === 'GET')).toBe(true);
  });

  it('keeps the message readable and uses channel metadata when the optional CSA lookup fails', async () => {
    refuseCsa = true;
    const result = await call('teams_get_message', { conversationId: fixture.conversationId, messageId: replyId });
    expect(result).toMatchObject({ success: true, content: 'Reply', teamName: 'Example team', teamId: 'example-group' });
    expect(result.channelName).toBeUndefined();
    const url = new URL(result.messageLink);
    expect(url.searchParams.get('context')).toBeNull();
    expect(url.searchParams.get('groupId')).toBe('example-group');
    expect(url.searchParams.get('parentMessageId')).toBe(rootId);
  });

  it.each([false, true])('returns the channel location and correct parent in search results (scoped ID: %s)', async scoped => {
    scopedSearchThread = scoped;
    const result = await call('teams_search', { query: 'Example reply', maxResults: 1, size: 1 });
    expect(result).toMatchObject({ success: true, resultCount: 1, results: [{
      conversationId: fixture.conversationId, teamName: 'Example team', channelName: 'Announcements',
      teamId: 'example-group', threadRootId: rootId,
    }] });
    assertChannelLink(result.results[0].messageLink, replyId, rootId);
  });
  it.each([
    ['teams_get_saved_messages', 'messages', 'messageLink', replyId, rootId],
    ['teams_get_followed_threads', 'threads', 'messageLink', rootId, rootId],
    ['teams_get_activity', 'activities', 'activityLink', replyId, rootId],
  ])('uses channel location in referenced messages returned by %s', async (tool, collection, linkField, messageId, parentId) => {
    const result = await call(tool, { limit: 3 });
    expect(result.success).toBe(true);
    const item = result[collection][0];
    expect(item).toMatchObject({ teamName: 'Example team', channelName: 'Announcements', teamId: 'example-group' });
    assertChannelLink(item[linkField], messageId, parentId);
    expect(requests.every(request => request.method === 'GET')).toBe(true);
  });
  it('preserves the verified group ID when CSA omits it from a channel', async () => {
    omitCsaGroup = true;
    expect(await call('teams_list_chats', { limit: 10 })).toMatchObject({ success: true, conversations: [{
      teamName: 'Example team', channelName: 'Announcements', teamId: 'example-group',
    }] });
  });

  it('recognises legacy channel threadType metadata when CSA and productThreadType are unavailable', async () => {
    refuseCsa = true;
    metadataProperties = { threadType: 'topic', spaceThreadTopic: 'Example team', topicThreadTopic: 'Announcements' };
    const result = await call('teams_get_message', { conversationId: fixture.conversationId, messageId: replyId });
    expect(result).toMatchObject({ success: true, teamName: 'Example team', channelName: 'Announcements' });
    const url = new URL(result.messageLink);
    expect(url.searchParams.get('context')).toBeNull();
    expect(url.searchParams.get('parentMessageId')).toBe(rootId);
  });
  it.each([
    ['teams_search', 'results', 'messageLink'],
    ['teams_get_saved_messages', 'messages', 'messageLink'],
    ['teams_get_followed_threads', 'threads', 'messageLink'],
    ['teams_get_activity', 'activities', 'activityLink'],
  ])('R2: keeps channel links when CSA is unavailable in %s', async (tool, collection, linkField) => {
    refuseCsa = true;
    const result = await call(tool, tool === 'teams_search' ? { query: 'Example reply', size: 1 } : { limit: 3 });
    expect(result.success).toBe(true);
    const item = result[collection][0];
    expect(item).toMatchObject({ teamName: 'Example team', teamId: 'example-group' });
    const url = new URL(item[linkField]);
    expect(url.searchParams.get('context')).toBeNull();
    expect(url.searchParams.get('groupId')).toBe('example-group');
    expect(url.searchParams.has('parentMessageId')).toBe(true);
  });
  it.each([[false, false], [false, true], [true, true]])(
    'R1: resolves activity references independently of virtual IDs and clumps (thread: %s, system clump: %s)', async (thread, systemClump) => {
      activityThreadReference = thread;
      activitySystemClump = systemClump;
      const result = await call('teams_get_activity', { limit: 3 });
      const activity = result.activities[0];
      const sourceId = thread ? rootId : replyId;
      expect(activity).toMatchObject({ id: '1794290999999', conversationId: fixture.conversationId, sourceMessageId: sourceId });
      assertChannelLink(activity.activityLink, sourceId, rootId);
    }
  );
  it.each([
    ['teams_get_saved_messages', 'messages', 'messageLink'],
    ['teams_get_activity', 'activities', 'activityLink'],
  ])('R3: resolves the actual parent from the original reply for %s', async (tool, collection, linkField) => {
    const result = await call(tool, { limit: 3 });
    assertChannelLink(result[collection][0][linkField], replyId, rootId);
    expect(requests.filter(request => request.path.endsWith(`/messages/${replyId}`))).toHaveLength(1);
  });

  it.each([
    ['teams_get_saved_messages', 'messages', 'messageLink'],
    ['teams_get_activity', 'activities', 'activityLink'],
  ])('R3: preserves content without inventing a thread link when the source reply is unavailable in %s', async (tool, collection, linkField) => {
    refuseSourceMessage = true;
    const result = await call(tool, { limit: 3 });
    expect(result.success).toBe(true);
    expect(result[collection][0].content).toBe('Reply');
    expect(result[collection][0][linkField]).toBeUndefined();
  });
  it.each([
    ['teams_get_saved_messages', 'messages', 'messageLink', '19:legacy@thread.skype'],
    ['teams_get_saved_messages', 'messages', 'messageLink', '19:modern@thread.tacv2'],
    ['teams_get_activity', 'activities', 'activityLink', '19:legacy@thread.skype'],
    ['teams_get_activity', 'activities', 'activityLink', '19:modern@thread.tacv2'],
    ['teams_search', 'results', 'messageLink', '19:legacy@thread.skype'],
  ])('R4: preserves data without an unverified link when both metadata sources fail in %s (%s, %s, %s)', async (tool, collection, linkField, conversationId) => {
    fixture.conversationId = conversationId;
    refuseCsa = true;
    refuseConversationMetadata = true;
    const result = await call(tool, tool === 'teams_search' ? { query: 'Example reply', size: 1 } : { limit: 3 });
    expect(result.success).toBe(true);
    expect(result[collection]).toHaveLength(1);
    expect(result[collection][0].content).toBeTruthy();
    expect(result[collection][0][linkField]).toBeUndefined();
  });

  it('R4: preserves valid chat links for a legacy conversation verified as Chat', async () => {
    refuseCsa = true;
    metadataProperties = { productThreadType: 'Chat', threadType: 'chat', topic: 'Friends' };
    const result = await call('teams_get_saved_messages', { limit: 3 });
    const url = new URL(result.messages[0].messageLink);
    expect(url.searchParams.get('context')).toBe('{"contextType":"chat"}');
    expect(url.searchParams.get('groupId')).toBeNull();
  });
  it('still blocks markRead:true and send tools before any network access', async () => {
    expect(await call('teams_get_thread', { conversationId: fixture.conversationId, markRead: true })).toMatchObject({ success: false, errorCode: 'ACCESS_DENIED' });
    expect(await call('teams_send_message', { conversationId: fixture.conversationId, content: 'Must not send' })).toMatchObject({ success: false, errorCode: 'ACCESS_DENIED' });
    expect(requests).toHaveLength(0);
  });
});

it('includes appointments and all-day events on request, never cancelled events', async () => {
  const filters: string[] = [];
  vi.stubGlobal('fetch', vi.fn(async (input: string) => {
    filters.push(new URL(input).searchParams.get('$filter')!);
    return json({ value: [{ objectId: 'sprint', isAppointment: true, isAllDayEvent: true }] });
  }));
  await call('teams_get_meetings', {});
  const result = await call('teams_get_meetings', { includeAppointmentsAndAllDay: true });
  expect(filters).toEqual([
    'isAppointment eq false and isAllDayEvent eq false and isCancelled eq false',
    'isCancelled eq false',
  ]);
  expect(result.meetings[0]).toMatchObject({ isAppointment: true, isAllDayEvent: true });
});

it('readAndSend adds only non-read-only sending and keeps restricted options blocked', async () => {
  const before = (await client.listTools()).tools.map(t => t.name);
  vi.stubEnv('MSTEAMS_ACCESS_MODE', 'readAndSend');
  const tools = (await client.listTools()).tools;
  expect(tools.filter(t => !before.includes(t.name)).map(t => t.name)).toEqual(['teams_send_message']);
  expect(tools.find(t => t.name === 'teams_send_message')?.annotations?.readOnlyHint).toBe(false);
  expect(tools.find(t => t.name === 'teams_get_thread')?.annotations?.readOnlyHint).toBe(true);
  for (const name of ['teams_delete_message', 'teams_edit_message', 'teams_get_thread', 'teams_login']) {
    expect(await call(name, { markRead: true, forceNew: true })).toMatchObject({ errorCode: 'ACCESS_DENIED' });
  }
  expect(requests).toHaveLength(0);
  for (const conversationId of ['48:notes', '19:example@thread.v2', fixture.conversationId]) {
    expect(await call('teams_send_message', { conversationId, content: 'Test' })).toMatchObject({ success: true });
    expect(requests.at(-1)).toMatchObject({ method: 'POST', path: expect.stringContaining(conversationId) });
  }
});

it.each([false, true])('does not repeat a timed-out send (scheduled: %s)', async scheduled => {
  vi.stubEnv('MSTEAMS_ACCESS_MODE', 'readAndSend');
  const send = vi.fn(async () => { throw Object.assign(new Error('Timeout'), { name: 'AbortError' }); });
  vi.stubGlobal('fetch', send);
  const result = await call('teams_send_message', {
    conversationId: '19:example@thread.v2', content: 'Test',
    scheduleAt: scheduled ? new Date(Date.now() + 3600000).toISOString() : undefined,
  });
  expect(result).toMatchObject({ success: false, errorCode: 'TIMEOUT' });
  expect(send).toHaveBeenCalledTimes(1);
});

const event = {
  subject: 'Sprint 06', start: '2027-03-08', end: '2027-03-21',
  body: 'Example', showAs: 'free', attendees: ['person@example.com'],
  transactionId: 'aa5c44a6-ae09-4a51-8a33-5c346ef720d8',
};

it('exposes event creation only with explicit write access', async () => {
  for (const mode of ['readOnly', 'readAndSend']) {
    vi.stubEnv('MSTEAMS_ACCESS_MODE', mode);
    expect((await client.listTools()).tools.some(t => t.name === 'teams_create_event')).toBe(false);
    expect(await call('teams_create_event', event)).toMatchObject({ errorCode: 'ACCESS_DENIED' });
  }
  const before = (await client.listTools()).tools.map(t => t.name);
  vi.stubEnv('MSTEAMS_ACCESS_MODE', 'readSendCreate');
  const added = (await client.listTools()).tools.filter(t => !before.includes(t.name));
  expect(added.map(t => t.name)).toEqual(['teams_create_event']);
  expect(added[0].annotations?.readOnlyHint).toBe(false);
  expect(added[0].inputSchema.properties).toHaveProperty('attendees');
  expect(requests).toHaveLength(0);
});

it('creates an all-day Graph event with explicit invitees and stable transaction ID', async () => {
  vi.stubEnv('MSTEAMS_ACCESS_MODE', 'readSendCreate');
  const post = vi.fn(async (_url: string, _init: RequestInit) => json({ id: 'created' }, 201));
  vi.stubGlobal('fetch', post);
  expect(await call('teams_create_event', event)).toMatchObject({ success: true, id: 'created' });
  const [url, init] = post.mock.calls[0];
  expect(url).toBe('https://graph.microsoft.com/v1.0/me/events');
  expect(init).toMatchObject({ method: 'POST', redirect: 'error', headers: {
    Authorization: 'Bearer synthetic-graph', 'Content-Type': 'application/json',
  } });
  expect(JSON.parse(String(init.body))).toEqual({
    subject: event.subject, transactionId: event.transactionId, showAs: 'free',
    start: { dateTime: '2027-03-08T00:00:00', timeZone: 'UTC' },
    end: { dateTime: '2027-03-21T00:00:00', timeZone: 'UTC' },
    isAllDay: true, isReminderOn: false, body: { contentType: 'text', content: 'Example' },
    attendees: [{ emailAddress: { address: 'person@example.com' }, type: 'required' }],
  });
});

it('creates a timed event without invitations by default', async () => {
  vi.stubEnv('MSTEAMS_ACCESS_MODE', 'readSendCreate');
  const post = vi.fn(async (_url: string, _init: RequestInit) => json({ id: 'timed' }, 201));
  vi.stubGlobal('fetch', post);
  expect(await call('teams_create_event', {
    subject: 'Test', start: '2027-03-08T09:00:00Z', end: '2027-03-08T10:00:00Z', transactionId: event.transactionId,
  })).toMatchObject({ id: 'timed' });
  expect(JSON.parse(String(post.mock.calls[0][1].body))).toMatchObject({
    isAllDay: false, attendees: [], showAs: 'busy', start: { dateTime: '2027-03-08T09:00:00' },
  });
});

it('rejects invalid dates, recipients and unsupported fields before sending', async () => {
  vi.stubEnv('MSTEAMS_ACCESS_MODE', 'readSendCreate');
  for (const change of [{ end: event.start }, { start: '2027-02-29' }, { end: '2027-03-22T00:00:00Z' },
    { attendees: ['bad'] }, { transactionId: '' }, { calendarId: 'other' }]) {
    expect(await call('teams_create_event', { ...event, ...change })).toMatchObject({
      errorCode: 'INVALID_INPUT', error: expect.stringContaining('Invalid input:'),
    });
  }
  expect(requests).toHaveLength(0);
});

it.each([403, 201, 0])('never reports false success or replays an uncertain event POST (%s)', async status => {
  vi.stubEnv('MSTEAMS_ACCESS_MODE', 'readSendCreate');
  const post = vi.fn(async () => {
    if (!status) throw Object.assign(new Error('Timeout'), { name: 'AbortError' });
    return json({}, status);
  });
  vi.stubGlobal('fetch', post);
  expect(await call('teams_create_event', event)).toMatchObject({ success: false, retryable: false });
  expect(post).toHaveBeenCalledTimes(1);
});

describe('untrusted Teams identifiers', () => {
  it.each([
    ['teams_get_message', { messageId: 'other/path' }],
    ['teams_delete_message', { messageId: '100?other=1' }],
    ['teams_edit_message', { messageId: '..', content: 'Test' }],
    ['teams_add_reaction', { messageId: '100%2fother', emoji: 'like' }],
    ['teams_send_message', { conversationId: '..', content: 'Test' }],
    ['teams_get_thread', { fromUrl: 'https://other.invalid/l/message/19:chat/123' }],
    ['teams_get_thread', { fromUrl: 'https://teams.microsoft.com/?ref=/l/message/19:chat/123' }],
    ['teams_get_thread', { fromUrl: 'https://teams.microsoft.com/l/message/a%2Fb/123' }],
    ['teams_get_thread', { fromUrl: 'https://teams.microsoft.com/l/message/19:chat/123?parentMessageId=a%2Fb' }],
    ['teams_get_transcript', { threadId: "meeting'one" }],
  ] as const)('rejects invalid routing data in %s before HTTP', async (tool, args) => {
    vi.stubEnv('MSTEAMS_ACCESS_MODE', 'fullAccess');
    const result = await call(tool, { conversationId: fixture.conversationId, ...args });
    expect(requests).toHaveLength(0);
    expect(result.errorCode).toBe('INVALID_INPUT');
  });
});

it('does not reauthenticate or resubmit a write when Teams rejects it', async () => {
  vi.stubEnv('MSTEAMS_ACCESS_MODE', 'readAndSend');
  const renew = vi.spyOn(refresh, 'refreshTokensViaBrowser').mockResolvedValue({ ok: true, value: undefined });
  const post = vi.fn(async () => json({}, 401));
  vi.stubGlobal('fetch', post);
  const result = await call('teams_send_message', { content: 'Test' });
  expect(post).toHaveBeenCalledOnce();
  expect(renew).not.toHaveBeenCalled();
  expect(result).toMatchObject({ success: false, retryable: false });
  expect(result.suggestions.join(' ')).not.toContain('forceNew');
});

it('does not recommend an automatic retry after an uncertain send', async () => {
  vi.stubEnv('MSTEAMS_ACCESS_MODE', 'readAndSend');
  vi.stubGlobal('fetch', vi.fn(async () => json({}, 503)));
  const result = await call('teams_send_message', { content: 'Test' });
  expect(result).toMatchObject({ success: false, retryable: false });
  expect(result.suggestions.join(' ')).not.toContain('Retry the request');
});

it.each(['readAndSend', 'readSendCreate', 'fullAccess'])('does not create a thread for two unrelated users in %s', async mode => {
  vi.stubEnv('MSTEAMS_ACCESS_MODE', mode);
  const post = vi.fn(async () => json({}, 404));
  vi.stubGlobal('fetch', post);
  await call('teams_send_message', {
    conversationId: '19:bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb_cccccccc-cccc-cccc-cccc-cccccccccccc@unq.gbl.spaces',
    content: 'Test',
  });
  expect(post).toHaveBeenCalledOnce();
});

function deferred<T>() {
  let resolve!: (value: T) => void;
  let reject!: (reason: Error) => void;
  const promise = new Promise<T>((success, failure) => { resolve = success; reject = failure; });
  return { promise, resolve, reject };
}

it('keeps login exclusive, releases on failure, and redacts unexpected errors', async () => {
  const started = deferred<void>();
  const finish = deferred<never>();
  const login = vi.spyOn(getTool('teams_login')!, 'handler').mockImplementationOnce(() => {
    started.resolve();
    return finish.promise;
  }).mockResolvedValue({ success: true, data: {} });
  const active = call('teams_login', {});
  await started.promise;
  try {
    expect(await call('teams_login', {})).toMatchObject({ success: false });
    expect(login).toHaveBeenCalledOnce();
    expect(await call('teams_get_thread', { conversationId: fixture.conversationId })).toMatchObject({ success: false });
    expect(requests).toHaveLength(0);
  } finally {
    finish.reject(new Error('SYNTHETIC_UNEXPECTED_SECRET'));
  }
  expect(JSON.stringify(await active)).not.toContain('SYNTHETIC_UNEXPECTED_SECRET');
  expect(await call('teams_login', {})).toMatchObject({ success: true });
});

it('protects an in-flight call from a concurrent account reset', async () => {
  vi.stubEnv('MSTEAMS_ACCESS_MODE', 'fullAccess');
  const started = deferred<void>();
  const finish = deferred<Response>();
  const login = vi.spyOn(getTool('teams_login')!, 'handler').mockResolvedValue({ success: true, data: {} });
  vi.stubGlobal('fetch', vi.fn(() => { started.resolve(); return finish.promise; }));
  const active = call('teams_send_message', { content: 'Test' });
  await started.promise;
  try {
    expect(await call('teams_login', { forceNew: true })).toMatchObject({ success: false });
    expect(login).not.toHaveBeenCalled();
  } finally {
    finish.resolve(json({ OriginalArrivalTime: 123 }));
    await active;
  }
  expect(await call('teams_login', { forceNew: true })).toMatchObject({ success: true });
});

it('allows the first send to create a direct chat with the authenticated participant', async () => {
  vi.stubEnv('MSTEAMS_ACCESS_MODE', 'readAndSend');
  const post = vi.fn().mockResolvedValueOnce(json({}, 404)).mockResolvedValueOnce(json({}, 201))
    .mockResolvedValueOnce(json({ OriginalArrivalTime: 123 }));
  vi.stubGlobal('fetch', post);
  const result = await call('teams_send_message', {
    conversationId: '19:aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa_bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb@unq.gbl.spaces',
    content: 'Test',
  });
  expect(result).toMatchObject({ success: true, serverMessageId: '123' });
  expect(post).toHaveBeenCalledTimes(3);
  expect(post.mock.calls[0][1].body).toBe(post.mock.calls[2][1].body);
});

it('keeps secrets from rejected URLs and malformed transcript data out of diagnostics', async () => {
  const rejected = await call('teams_get_thread', { fromUrl: 'https://other.invalid/?token=SYNTHETIC_SECRET' });
  expect(rejected.errorCode).toBe('INVALID_INPUT');
  expect(JSON.stringify(rejected)).not.toContain('SYNTHETIC_SECRET');
});

it('returns a safe error for invalid transcript JSON', async () => {
  vi.stubGlobal('fetch', vi.fn(async () => json({
    value: [{ ItemProperties: { Default: { TranscriptJson: 'SYNTHETIC_SECRET' } } }],
  })));
  const result = await call('teams_get_transcript', { threadId: '19:meeting_example@thread.v2' });
  expect(result.success).toBe(false);
  expect(JSON.stringify(result)).not.toContain('SYNTHETIC');
});

it('rejects invalid transcript dates before HTTP', async () => {
  const result = await call('teams_get_transcript', { threadId: '19:meeting_example@thread.v2', meetingDate: 'invalid' });
  expect(result.errorCode).toBe('INVALID_INPUT');
  expect(requests).toHaveLength(0);
});

it('keeps internal failures out of MCP resource reads', async () => {
  vi.spyOn(tokens, 'getUserProfile').mockImplementationOnce(() => {
    throw new Error('SYNTHETIC_RESOURCE_SECRET');
  });
  await expect(client.readResource({ uri: 'teams://me/profile' })).rejects.toThrow('Teams resource unavailable');
  const login = vi.spyOn(getTool('teams_login')!, 'handler').mockResolvedValue({ success: true, data: {} });
  expect(await call('teams_login', {})).toMatchObject({ success: true });
  expect(login).toHaveBeenCalledOnce();
});

it.each([401, 403])('discards only rejected calendar credentials and never replays creation (%s)', async status => {
  vi.stubEnv('MSTEAMS_ACCESS_MODE', 'readSendCreate');
  const invalidate = vi.spyOn(tokens, 'invalidateAccessToken').mockImplementation(() => {});
  const post = vi.fn(async () => json({}, status));
  vi.stubGlobal('fetch', post);
  expect(await call('teams_create_event', event)).toMatchObject({
    success: false, retryable: false, errorCode: status === 401 ? 'AUTH_INTERACTION_REQUIRED' : 'ACCESS_DENIED',
  });
  expect(post).toHaveBeenCalledOnce();
  if (status === 401) expect(invalidate).toHaveBeenCalledExactlyOnceWith('synthetic-graph');
  else expect(invalidate).not.toHaveBeenCalled();
});

it('does not send immediately when an explicit schedule is empty', async () => {
  vi.stubEnv('MSTEAMS_ACCESS_MODE', 'readAndSend');
  const result = await call('teams_send_message', { content: 'Test', scheduleAt: '' });
  expect(requests).toHaveLength(0);
  expect(result.errorCode).toBe('INVALID_INPUT');
});

describe('recurring meeting transcript selection', () => {
  const threadId = '19:meeting_example@thread.v2';
  const recordedAt = '2027-03-07T23:15:00Z';
  const later = '2027-03-08T23:15:00Z';
  const meetingDate = '2027-03-08T00:10:00+01:00';

  it.each([
    [meetingDate, recordedAt],
    ['2027-03-08', later],
    ['2027-03-08T00:10:00', later],
  ])('selects by recording start in the requested offset or UTC (%s)', async (date, expected) => {
    const item = (start: string) => ({ ItemProperties: { Default: {
      RecordingStartDateTime: start,
      TranscriptJson: JSON.stringify({ entries: [{ text: start }] }),
    } } });
    vi.stubGlobal('fetch', vi.fn(async () => json({ value: [item(later), item(recordedAt)] })));
    expect(await call('teams_get_transcript', { threadId, meetingDate: date })).toMatchObject({
      success: true, recordingStartTime: expected, transcript: expect.stringContaining(expected),
    });
  });

  it('does not trust an undated recording or a different day in the same index window', async () => {
    const http = vi.fn().mockResolvedValueOnce(json({ value: [
      { ItemProperties: { Default: { TranscriptJson: JSON.stringify({ entries: [{ text: 'undated' }] }) } } },
      { ItemProperties: { Default: { RecordingStartDateTime: later } } },
    ] })).mockResolvedValueOnce(json({ messages: [] }));
    vi.stubGlobal('fetch', http);
    expect(await call('teams_get_transcript', { threadId, meetingDate })).toMatchObject({
      success: false, errorCode: 'NOT_FOUND',
    });
  });

  it('does not present a synthetic timestamp as the chat post time', async () => {
    const http = vi.fn().mockResolvedValueOnce(json({ value: [] }))
      .mockResolvedValueOnce(json({ messages: [{
        id: 'opaque', messagetype: 'RichText/Html',
        content: '<item type="amsTranscript" uri="https://emea.asyncgw.teams.microsoft.com/v1/objects/id/content/amsTranscript"></item>',
      }] }))
      .mockResolvedValueOnce(new Response('WEBVTT\n\n00:00:01.000 --> 00:00:02.000\n<v Test>Hello</v>'));
    vi.stubGlobal('fetch', http);
    const result = await call('teams_get_transcript', { threadId });
    expect(result.success).toBe(true);
    expect(result).not.toHaveProperty('recordingMessageTime');
  });

  it.each([
    { RecordingEndDateTime: recordedAt },
    { RecordingStartDateTime: '2027-03-08T11:00:00' },
    { RecordingStartDateTime: '2027-02-36T11:00:00Z' },
  ])('rejects unknown starts for dated lookups even if the recording ends after midnight (%o)', async metadata => {
    const http = vi.fn().mockResolvedValueOnce(json({ value: [{ ItemProperties: { Default: {
      ...metadata, TranscriptJson: JSON.stringify({ entries: [{ text: 'uncertain' }] }),
    } } }] })).mockResolvedValueOnce(json({ messages: [] }));
    vi.stubGlobal('fetch', http);
    expect(await call('teams_get_transcript', { threadId, meetingDate })).toMatchObject({
      success: false, errorCode: 'NOT_FOUND',
    });
    expect(http).toHaveBeenCalledOnce();
  });

  it.each([
    [meetingDate, null],
    ['2027-03-08', null],
    [undefined, 'second'],
  ] as const)('never treats a delayed chat post as evidence of the recording day (%s)', async (date, expected) => {
    const link = (id: string) => 'https://emea.asyncgw.teams.microsoft.com/v1/objects/' + id + '/content/amsTranscript';
    const message = (time: string, id: string) => ({
      id: String(Date.parse(time)), originalarrivaltime: time, messagetype: 'RichText/Html',
      content: '<item type="amsTranscript" uri="' + link(id) + '"></item>',
    });
    const http = vi.fn().mockResolvedValueOnce(json({ value: [] }))
      .mockResolvedValueOnce(json({ messages: [message(later, 'second'), message(recordedAt, 'first')] }))
      .mockResolvedValueOnce(new Response('WEBVTT\n\n00:00:01.000 --> 00:00:02.000\n<v Test>Hello</v>'));
    vi.stubGlobal('fetch', http);
    const result = await call('teams_get_transcript', { threadId, meetingDate: date });
    if (expected) {
      expect(http.mock.calls[2][0]).toBe(link(expected));
      expect(result).toMatchObject({
        success: true, transcript: expect.stringContaining('Hello'),
        recordingMessageTime: later,
      });
      expect(result).not.toHaveProperty('recordingEndTime');
    } else {
      expect(http).toHaveBeenCalledOnce();
      expect(result).toMatchObject({ success: false, errorCode: 'NOT_FOUND' });
    }
  });
});

describe('MCP request cancellation', () => {
  it('does not replay a read cancelled during shared authentication', async () => {
    const started = deferred<void>();
    const finish = deferred<void>();
    vi.spyOn(refresh, 'refreshTokensViaBrowser').mockImplementation(async () => {
      started.resolve();
      await finish.promise;
      return { ok: true, value: undefined };
    });
    const handler = vi.spyOn(getTool('teams_get_thread')!, 'handler');
    vi.spyOn(getTool('teams_login')!, 'handler').mockResolvedValue({ success: true, data: {} });
    vi.stubGlobal('fetch', vi.fn(async () => json({}, 401)));
    const controller = new AbortController();
    const active = client.callTool({ name: 'teams_get_thread', arguments: {
      conversationId: fixture.conversationId,
    } }, undefined, { signal: controller.signal });
    await started.promise;
    controller.abort();
    await expect(active).rejects.toThrow();
    finish.resolve();
    // Exclusive login only becomes available when the cancelled request settles.
    await vi.waitFor(async () => expect(await call('teams_login', {})).toMatchObject({ success: true }));
    expect(handler).toHaveBeenCalledOnce();
  });

  it('prevents a pending calendar POST without cancelling another call', async () => {
    vi.stubEnv('MSTEAMS_ACCESS_MODE', 'readSendCreate');
    const started = deferred<void>();
    const finish = deferred<void>();
    vi.spyOn(guards, 'requireGraphTokenAsync').mockImplementationOnce(async () => {
      started.resolve();
      await finish.promise;
      return { ok: true, value: 'synthetic-graph' };
    });
    const handler = vi.spyOn(getTool('teams_create_event')!, 'handler');
    const post = vi.fn(async () => json({ id: 'created' }, 201));
    vi.stubGlobal('fetch', post);
    const controller = new AbortController();
    const active = client.callTool({ name: 'teams_create_event', arguments: event }, undefined, { signal: controller.signal });
    await started.promise;
    controller.abort();
    await expect(active).rejects.toThrow();
    try {
      expect(await call('teams_create_event', { ...event, subject: 'Independent' })).toMatchObject({ success: true });
    } finally {
      finish.resolve();
      await handler.mock.results[0].value;
    }
    expect(post).toHaveBeenCalledOnce();
  });

  it('does not send after cancellation during direct chat creation', async () => {
    vi.stubEnv('MSTEAMS_ACCESS_MODE', 'readAndSend');
    const started = deferred<void>();
    const finish = deferred<Response>();
    const post = vi.fn().mockResolvedValueOnce(json({}, 404))
      .mockImplementationOnce(() => { started.resolve(); return finish.promise; })
      .mockResolvedValueOnce(json({ OriginalArrivalTime: 123 }));
    vi.stubGlobal('fetch', post);
    const handler = vi.spyOn(getTool('teams_send_message')!, 'handler');
    const controller = new AbortController();
    const active = client.callTool({ name: 'teams_send_message', arguments: {
      conversationId: '19:aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa_bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb@unq.gbl.spaces',
      content: 'Test',
    } }, undefined, { signal: controller.signal });
    await started.promise;
    controller.abort();
    await expect(active).rejects.toThrow();
    finish.resolve(json({}, 201));
    await handler.mock.results[0].value;
    expect(post).toHaveBeenCalledTimes(2);
    expect(post.mock.calls[1][1].signal.aborted).toBe(true);
  });

  it('aborts a streaming download and removes the partial file', async () => {
    vi.stubEnv('MSTEAMS_ACCESS_MODE', 'fullAccess');
    const dir = await mkdtemp(join(tmpdir(), 'teams-cancel-'));
    const outputPath = join(dir, 'cancel.bin');
    try {
      vi.spyOn(downloadPolicy, 'resolveDownloadPath').mockReturnValue(outputPath);
      vi.spyOn(downloadPolicy, 'prepareDownloadDirectory').mockImplementation(() => {});
      const started = deferred<ReadableStreamDefaultController<Uint8Array>>();
      const http = vi.fn().mockResolvedValueOnce(json({
        file: {}, size: 1, '@microsoft.graph.downloadUrl': 'https://example.sharepoint.com/download',
      })).mockImplementationOnce(async () => new Response(new ReadableStream<Uint8Array>({
        start(stream) { stream.enqueue(new Uint8Array([42])); },
        pull(stream) { started.resolve(stream); },
      })));
      vi.stubGlobal('fetch', http);
      const handler = vi.spyOn(getTool('teams_download_file')!, 'handler');
      const controller = new AbortController();
      const active = client.callTool({ name: 'teams_download_file', arguments: {
        url: 'https://example.sharepoint.com/test', outputPath,
      } }, undefined, { signal: controller.signal });
      const stream = await started.promise;
      controller.abort();
      await expect(active).rejects.toThrow();
      const signal = http.mock.calls[1][1].signal;
      if (!signal.aborted) stream.close();
      await handler.mock.results[0].value;
      expect(existsSync(outputPath)).toBe(false);
      expect(signal.aborted).toBe(true);
    } finally {
      await rm(outputPath, { force: true });
      await rmdir(dir);
    }
  });
});
