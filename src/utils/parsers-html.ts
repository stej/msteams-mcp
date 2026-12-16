/**
 * HTML parsing and escaping utilities.
 */

import { Parser } from 'htmlparser2';
import type { ExtractedLink } from '../types/teams.js';

// Re-export ExtractedLink so existing imports from parsers.ts continue to work
export type { ExtractedLink };

/**
 * Extracts links from HTML content before stripping.
 * Returns an array of { url, text, contentType? } objects.
 *
 * Parses both:
 * - <a href="...">text</a> - standard HTML links
 * - <item type="..." uri="..."> - Teams recording/transcript URIs (amsTranscript, onedriveForBusinessVideo, etc.)
 *   Handles type and uri in either order.
 */
export function extractLinks(html: string): ExtractedLink[] {
  const links: ExtractedLink[] = [];

  const seen = new Set<string>();
  let anchor: { url: string; text: string } | undefined;
  new Parser({
    onopentag(name, attrs) {
      if (name === 'a') {
        anchor = attrs.href && sanitizeLinkUrl(attrs.href) !== '#' ? { url: attrs.href, text: '' } : undefined;
      }
      if (name === 'item' && attrs.type && attrs.uri && sanitizeLinkUrl(attrs.uri) !== '#' && !seen.has(attrs.uri)) {
        seen.add(attrs.uri);
        links.push({ url: attrs.uri, text: attrs.type, contentType: attrs.type });
      }
    },
    ontext(text) {
      if (anchor) anchor.text += text;
    },
    onclosetag(name) {
      if (name === 'a' && anchor) {
        links.push({ url: anchor.url, text: anchor.text.replace(/\s+/g, ' ').trim() || anchor.url });
        anchor = undefined;
      }
    },
  }).end(html);
  return links;
}

/** Decode entities once and preserve word boundaries between tags. */
export function stripHtml(html: string): string {
  let text = '';
  new Parser({
    onopentag() { text += ' '; },
    ontext(value) { text += value; },
    onclosetag() { text += ' '; },
  }).end(html);
  return text.replace(/\s+/g, ' ').trim();
}

/**
 * Escapes HTML special characters in text.
 */
export function escapeHtmlChars(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/** Only HTTP(S), mail and local relative links are useful in messages. */
export function sanitizeLinkUrl(url: string): string {
  // Reject ambiguous whitespace, protocol-relative paths and Windows separators.
  // eslint-disable-next-line no-control-regex
  if (url !== url.trim() || /[\x00-\x1f\x7f\\]/.test(url) || url.startsWith('//')) return '#';
  try {
    const parsed = new URL(url, 'https://teams.microsoft.com');
    if (parsed.username || parsed.password) return '#';
    return ['https:', 'http:', 'mailto:'].includes(parsed.protocol) ? url : '#';
  } catch {
    return '#';
  }
}
