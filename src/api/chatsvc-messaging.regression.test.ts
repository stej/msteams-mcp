import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
vi.mock('../auth/token-extractor.js', () => ({ getUserDisplayName: () => 'Synthetic User' }));
vi.mock('../utils/auth-guards.js', () => ({
  requireMessageAuthWithConfig: () => ({ ok: true, value: {
    auth: { skypeToken: 'SYNTHETIC_SKYPE', authToken: 'SYNTHETIC_AUTH', userMri: '8:orgid:aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa' },
    region: 'emea', baseUrl: 'https://teams.microsoft.com',
  } }),
  getTeamsBaseUrl: () => 'https://teams.microsoft.com',
  getTenantId: () => 'synthetic-tenant',
}));
import { getMessage, getThreadMessages, sendMessage } from './chatsvc-messaging.js';

const conversation = '19:aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa_bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb@unq.gbl.spaces';
const fetchMock = vi.fn<typeof fetch>();
function json(data: unknown, status = 200) {
  return new Response(JSON.stringify(data), { status, headers: { 'content-type': 'application/json' } });
}
beforeEach(() => { fetchMock.mockReset(); vi.stubGlobal('fetch', fetchMock); });
afterEach(() => vi.unstubAllGlobals());

describe('message content read contract', () => {
  it.each(['single', 'thread'])('preserves literal Text content in %s reads', async reader => {
    const content = 'Use <Widget> &amp; value\n  <a href="https://example.invalid">literal</a>';
    const message = { id: '1794229307274', messagetype: 'Text', content, originalarrivaltime: '2026-11-09T13:01:47.274Z' };
    fetchMock.mockResolvedValue(json(reader === 'single' ? message : { messages: [message] }));
    const result = reader === 'single' ? await getMessage(conversation, message.id) : await getThreadMessages(conversation);
    expect(result.ok).toBe(true);
    if (!result.ok) throw new Error('Expected successful synthetic read');
    const actual = 'messages' in result.value ? result.value.messages[0] : result.value;
    expect(actual.content).toBe(content);
    expect(actual.links).toBeUndefined();
  });
  it.each(['single', 'thread'])('still parses RichText/Html in %s reads', async reader => {
    const message = { id: '1794229307274', messagetype: 'RichText/Html', content: '<p>Hello &amp; <a href="https://example.invalid">link</a></p>' };
    fetchMock.mockResolvedValue(json(reader === 'single' ? message : { messages: [message] }));
    const result = reader === 'single' ? await getMessage(conversation, message.id) : await getThreadMessages(conversation);
    expect(result.ok).toBe(true);
    if (!result.ok) throw new Error('Expected successful synthetic read');
    const actual = 'messages' in result.value ? result.value.messages[0] : result.value;
    expect(actual.content).toBe('Hello & link');
    expect(actual.links).toEqual([{ url: 'https://example.invalid', text: 'link' }]);
  });
});

describe('first-message thread creation', () => {
  it.each([403, 503])('returns the creation failure HTTP %i instead of the original 404', async status => {
    fetchMock.mockResolvedValueOnce(json({}, 404)).mockResolvedValueOnce(json({}, status));
    const result = await sendMessage(conversation, 'hello');
    expect(result).toMatchObject({ ok: false, error: { code: status === 403 ? 'ACCESS_DENIED' : 'API_ERROR' } });
    expect(fetchMock).toHaveBeenCalledTimes(2);
  });
  it('only resends after successful thread creation', async () => {
    fetchMock.mockResolvedValueOnce(json({}, 404)).mockResolvedValueOnce(json({}, 201)).mockResolvedValueOnce(json({ OriginalArrivalTime: 123 }));
    expect(await sendMessage(conversation, 'hello')).toMatchObject({ ok: true });
    expect(fetchMock).toHaveBeenCalledTimes(3);
    expect(fetchMock.mock.calls[0][1]?.body).toBe(fetchMock.mock.calls[2][1]?.body);
  });
});

it('rejects a scheduled subject before posting a draft', async () => {
  fetchMock.mockResolvedValue(json({}));
  const result = await sendMessage(conversation, 'hello', { subject: 'Must not disappear', scheduleAt: '2099-01-01T10:00:00Z' });
  expect(result).toMatchObject({ ok: false, error: { code: 'INVALID_INPUT' } });
  expect(fetchMock).not.toHaveBeenCalled();
});
it.each([
  ['single', 'Event/Call'], ['thread', 'Event/Call'],
  ['single', 'RichText'], ['thread', 'RichText'],
  ['single', 'RichText/UriObject'], ['thread', 'RichText/UriObject'],
  ['single', 'RichText/Media_GenericFile'], ['thread', 'RichText/Media_GenericFile'],
])('preserves structured links in %s reads of %s', async (reader, messagetype) => {
  const message = { id: '1794229307274', messagetype,
    content: '<URIObject><a href="https://example.invalid">shared file</a><item type="amsTranscript" uri="https://emea.asyncgw.teams.microsoft.com/v1/objects/id/content/amsTranscript"></item></URIObject>',
  };
  fetchMock.mockResolvedValue(json(reader === 'single' ? message : { messages: [message] }));
  const result = reader === 'single' ? await getMessage(conversation, message.id) : await getThreadMessages(conversation);
  expect(result.ok).toBe(true);
  if (!result.ok) throw new Error('Expected successful synthetic read');
  const actual = 'messages' in result.value ? result.value.messages[0] : result.value;
  expect(actual.content).toBe('shared file');
  expect(actual.links).toEqual([
    { url: 'https://example.invalid', text: 'shared file' },
    { url: 'https://emea.asyncgw.teams.microsoft.com/v1/objects/id/content/amsTranscript', text: 'amsTranscript', contentType: 'amsTranscript' },
  ]);
});