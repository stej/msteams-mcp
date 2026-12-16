import { afterEach, expect, it, vi } from 'vitest';
import { stripVTControlCharacters } from 'node:util';
import { printFailure, printResponse } from './render.js';

afterEach(() => vi.restoreAllMocks());

it('keeps remote terminal control codes out of labels, fields and diagnostics', () => {
  const log = vi.spyOn(console, 'log').mockImplementation(() => {});
  const error = vi.spyOn(console, 'error').mockImplementation(() => {});
  const value = 'Hello\x1b[2J\x07\x9btest';
  printResponse({ messages: [{ content: value, sender: { displayName: value }, [value]: 'text' }] });
  printFailure({ error: value, suggestions: [value] });
  const lines = [...log.mock.calls, ...error.mock.calls].flat().map(String);
  expect(lines.join('')).toContain('Hello');
  for (const line of lines) {
    expect(line).not.toContain('\x1b[2J');
    expect(stripVTControlCharacters(line)).not.toContain('\x07');
    expect(line).not.toContain('\x9b');
  }
});
