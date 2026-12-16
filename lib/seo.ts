import type { Metadata } from 'next';

const SUFFIX = ' | Explore Excel';
const TITLE_MAX = 60;
const DESC_MAX = 155;

/**
 * Search results cut titles at roughly 60 characters. When the page title plus
 * the site suffix would run past that, drop the suffix rather than lose the end
 * of the title.
 */
export function pageTitle(title: string): Metadata['title'] {
  return title.length + SUFFIX.length > TITLE_MAX ? { absolute: title } : title;
}

/**
 * Meta descriptions are cut at about 155 characters. The on-page copy is often
 * longer, so keep whole sentences up to the limit, or end at a word with an
 * ellipsis if even the first sentence is too long.
 */
export function metaDescription(text: string): string {
  const clean = text.replace(/\s+/g, ' ').trim();
  if (clean.length <= DESC_MAX) return clean;
  const sentences = clean.match(/[^.!?]+[.!?]+(\s|$)/g) ?? [];
  let out = '';
  for (const s of sentences) {
    if ((out + s).trim().length > DESC_MAX) break;
    out += s;
  }
  out = out.trim();
  if (out.length >= 70) return out;
  const cut = clean.slice(0, DESC_MAX - 1);
  return `${cut.slice(0, cut.lastIndexOf(' ')).replace(/[\s,;:—–-]+$/, '')}…`;
}
