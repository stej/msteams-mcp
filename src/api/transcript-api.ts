/**
 * Transcript API client for meeting transcript operations.
 * 
 * Uses Substrate WorkingSetFiles API to fetch meeting transcripts.
 * The transcript is embedded as JSON in the WorkingSetFiles response,
 * using the same Substrate token already used for search.
 * 
 * Flow: threadId → Substrate WorkingSetFiles (filter by MeetingThreadId) → parse TranscriptJson
 */

import { z } from 'zod';
import { httpRequest } from '../utils/http.js';
import { type Result, ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import { requireMessageAuth, requireSubstrateTokenAsync } from '../utils/auth-guards.js';
import { formatTranscriptText, parseVttTranscript, type TranscriptEntry } from '../utils/parsers.js';
import { getThreadMessages, type ThreadMessage } from './chatsvc-messaging.js';
import { isTranscriptUrl } from '../security/network-policy.js';
import { MAX_THREAD_LIMIT } from '../constants.js';

// ─────────────────────────────────────────────────────────────────────────────
// Types
// ─────────────────────────────────────────────────────────────────────────────

/** Result of fetching a transcript. */
export interface TranscriptResult {
  /** Meeting title from the recording metadata. */
  meetingTitle?: string;
  /** Meeting thread ID used for the lookup. */
  threadId: string;
  /** When the recording started. */
  recordingStartTime?: string;
  /** When the recording ended. */
  recordingEndTime?: string;
  /** Timestamp of the chat post when recording metadata is unavailable. */
  recordingMessageTime?: string;
  /** Parsed transcript entries with timestamps and speakers. */
  entries: TranscriptEntry[];
  /** Formatted readable transcript text. */
  formattedText: string;
  /** Number of transcript entries. */
  entryCount: number;
  /** List of unique speakers in the transcript. */
  speakers: string[];
}

// ─────────────────────────────────────────────────────────────────────────────
// Constants
// ─────────────────────────────────────────────────────────────────────────────

const DAY_MS = 24 * 60 * 60 * 1000;

/** Substrate WorkingSetFiles endpoint for finding meeting recordings + transcripts. */
const WORKING_SET_FILES_URL = 'https://substrate.office.com/api/beta/me/WorkingSetFiles/';

/** Fields to select from WorkingSetFiles. */
const WORKING_SET_SELECT = [
  'SharePointItem',
  'Visualization',
  'ItemProperties/Default/MeetingCallId',
  'ItemProperties/Default/DriveId',
  'ItemProperties/Default/RecordingStartDateTime',
  'ItemProperties/Default/RecordingEndDateTime',
  'ItemProperties/Default/TranscriptJson',
  'ItemProperties/Default/DocumentLink',
].join(',');

// ─────────────────────────────────────────────────────────────────────────────
// API Functions
// ─────────────────────────────────────────────────────────────────────────────

interface Recording {
  ItemProperties?: { Default?: {
    RecordingStartDateTime?: string;
    RecordingEndDateTime?: string;
    TranscriptJson?: string;
  } };
  Visualization?: { Title?: string };
}

const recordingTime = z.iso.datetime({ offset: true });

function matchesDay(timestamp: string | undefined, dayStart: number | undefined): boolean {
  if (dayStart === undefined) return true;
  if (!timestamp || !recordingTime.safeParse(timestamp).success) return false;
  const time = Date.parse(timestamp);
  return time >= dayStart && time < dayStart + DAY_MS;
}

/** chatsvc falls back to the arrival time for a missing ID and can synthesize
 * "now" for an unreadable ID with no timestamp. Don't report a guessed date. */
function chatPostTime(message: ThreadMessage): string | undefined {
  return /^[1-9]\d{12}$/.test(message.id) || message.id === message.timestamp ? message.timestamp : undefined;
}

/**
 * Gets the transcript for a meeting by its thread ID.
 * 
 * Uses Substrate WorkingSetFiles to find the recording associated with the
 * meeting thread, then extracts the embedded TranscriptJson.
 * 
 * @param threadId - The meeting thread ID (e.g., "19:meeting_xxx@thread.v2")
 * @param meetingDate - ISO date string of the meeting (used to narrow the search window)
 * @returns Parsed transcript with entries and formatted text
 */
export async function getTranscriptContent(
  threadId: string,
  meetingDate?: string
): Promise<Result<TranscriptResult>> {
  const authResult = await requireSubstrateTokenAsync();
  if (!authResult.ok) return authResult;
  const token = authResult.value;

  // File creation can lag the meeting. Search broadly, then check the recording
  // day using the caller's offset, independently of the server's time zone.
  let dateFilter = '';
  let dayStart: number | undefined;
  if (meetingDate) {
    const offset = /(?:Z|[+-]\d\d:\d\d)$/.exec(meetingDate)?.[0] ?? 'Z';
    dayStart = Date.parse(meetingDate.slice(0, 10) + 'T00:00:00' + offset);
    const meetingTime = meetingDate.length === 10 ? dayStart
      : Date.parse(meetingDate.endsWith(offset) ? meetingDate : meetingDate + 'Z');
    const dayBefore = new Date(meetingTime - DAY_MS);
    const dayAfter = new Date(meetingTime + DAY_MS);
    dateFilter = ` AND FileCreatedTime gt ${dayBefore.toISOString()} AND FileCreatedTime lt ${dayAfter.toISOString()}`;
  }

  const filter = `ItemProperties/Default/MeetingThreadId eq '${threadId}'${dateFilter}`;
  const url = `${WORKING_SET_FILES_URL}?$filter=${encodeURIComponent(filter)}&$orderby=${encodeURIComponent('FileCreatedTime desc')}&$select=${encodeURIComponent(WORKING_SET_SELECT)}`;

  const response = await httpRequest<{ value?: Recording[] }>(
    url,
    {
      method: 'GET',
      headers: {
        'Authorization': `Bearer ${token}`,
        'Accept': 'application/json',
        'Content-Type': 'application/json',
        'Prefer': 'substrate.flexibleschema,outlook.data-source="Substrate",exchange.behavior="SubstrateFiles"',
      },
    }
  );

  if (!response.ok) {
    return response;
  }

  const item = response.value.data.value?.find(candidate => {
    const props = candidate.ItemProperties?.Default;
    return matchesDay(props?.RecordingStartDateTime, dayStart);
  });
  if (!item) {
    // Recording ends and chat links may be posted on a different day.
    if (dayStart !== undefined) {
      return err(createError(ErrorCode.NOT_FOUND,
        'No indexed recording with a verified start on the requested day. Chat links only identify the posting time.',
        { suggestions: ['Omit meetingDate only if you want the latest transcript for this thread'] }));
    }
    // WorkingSetFiles only indexes recordings in the user's own working set; a recording
    // stored in another organiser's OneDrive is reachable via the meeting chat instead.
    const fromChat = await getTranscriptFromMeetingChat(threadId);
    if (fromChat) return fromChat;
    return err(createError(
      ErrorCode.NOT_FOUND,
      'No recording found for this meeting. Transcription may not have been enabled, or the recording has not finished processing.',
      { suggestions: [
        'Check that transcription/recording was enabled during the meeting',
        'Wait a few minutes if the meeting just ended',
        'The meeting organiser must have recording enabled',
      ] }
    ));
  }

  const props = item.ItemProperties?.Default;

  // Extract TranscriptJson
  const transcriptJsonStr = props?.TranscriptJson;
  if (!transcriptJsonStr) {
    return err(createError(
      ErrorCode.NOT_FOUND,
      'Recording found but no transcript available. Transcription may not have been enabled for this meeting.',
      { suggestions: ['Check that transcription was enabled during the meeting'] }
    ));
  }

  // Parse the transcript JSON
  let transcriptData: { entries?: Array<Record<string, unknown>> };
  try {
    transcriptData = JSON.parse(transcriptJsonStr);
  } catch {
    return err(createError(
      ErrorCode.UNKNOWN,
      'Failed to parse transcript data.',
    ));
  }

  const rawEntries = transcriptData.entries || [];
  if (rawEntries.length === 0) {
    return err(createError(
      ErrorCode.NOT_FOUND,
      'Transcript is empty — no speech was detected during the meeting.',
    ));
  }

  // Map to TranscriptEntry format
  // Substrate returns timestamps with microsecond precision (extra 4 trailing zeros) — normalise to milliseconds
  const entries: TranscriptEntry[] = rawEntries.map(e => ({
    startTime: (e.startOffset as string || '').replace(/0{4}$/, ''),
    endTime: (e.endOffset as string || '').replace(/0{4}$/, ''),
    speaker: e.speakerDisplayName as string || '',
    text: e.text as string || '',
  }));

  return ok(buildTranscriptResult(threadId, entries, {
    meetingTitle: item.Visualization?.Title,
    recordingStartTime: props?.RecordingStartDateTime,
    recordingEndTime: props?.RecordingEndDateTime,
  }));
}

function buildTranscriptResult(
  threadId: string,
  entries: TranscriptEntry[],
  meta: Pick<TranscriptResult, 'meetingTitle' | 'recordingStartTime' | 'recordingEndTime' | 'recordingMessageTime'>
): TranscriptResult {
  return {
    ...meta,
    threadId,
    entries,
    formattedText: formatTranscriptText(entries),
    entryCount: entries.length,
    speakers: [...new Set(entries.map(e => e.speaker).filter(s => s.length > 0))],
  };
}

/**
 * Fallback: finds the newest recording message in the meeting chat and fetches its
 * `amsTranscript` (WebVTT) from the Teams async media gateway with the skype token.
 * Returns null when the chat has no transcript link, so the caller reports NOT_FOUND.
 */
async function getTranscriptFromMeetingChat(threadId: string): Promise<Result<TranscriptResult> | null> {
  const auth = requireMessageAuth();
  if (!auth.ok) return auth;

  // shortcut: only scans the newest MAX_THREAD_LIMIT messages, page back if busy meeting chats miss recordings
  const thread = await getThreadMessages(threadId, { limit: MAX_THREAD_LIMIT });
  if (!thread.ok) return thread;

  const recording = thread.value.messages.find(m => m.links?.some(l => l.contentType === 'amsTranscript'));
  const transcriptUrl = recording?.links?.find(l => l.contentType === 'amsTranscript')?.url;
  if (!recording || !transcriptUrl) return null;
  if (!isTranscriptUrl(transcriptUrl)) {
    return err(createError(ErrorCode.ACCESS_DENIED, 'The transcript destination is not allowed.', { retryable: false }));
  }

  const response = await httpRequest<string>(transcriptUrl, {
    method: 'GET',
    headers: { 'Authorization': `skype_token ${auth.value.skypeToken}` },
  });
  if (!response.ok) return response;

  const entries = parseVttTranscript(String(response.value.data));
  if (entries.length === 0) {
    return err(createError(ErrorCode.NOT_FOUND, 'Transcript is empty — no speech was detected during the meeting.'));
  }

  return ok(buildTranscriptResult(threadId, entries, {
    meetingTitle: recording.content.replace(/\s*Play$/, '') || undefined,
    recordingMessageTime: chatPostTime(recording),
  }));
}
