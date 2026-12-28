// Sends every page with a `publish:` date (blog, formulas, guides) to the WAK HQ dashboard's Sites screen, so the
// scheduled posts still to come show there. Run by the scheduled-publish workflow. Off until the HQ_INGEST_TOKEN
// secret is set; never fails a run.
//
// Usage: node scripts/hq-schedule.mjs

import { readdirSync, readFileSync } from 'node:fs';
import { toHq } from './telegram-alert.mjs';

const SITE = 'https://exploreexcel.com';
const BASE = { blog: '/blog', formulas: '/formulas', guides: '/learn' };

function front(text) {
  const block = text.split(/^---\s*$/m)[1] || '';
  const pick = (key) => {
    const m = block.match(new RegExp(`^${key}:\\s*(.+)$`, 'm'));
    return m ? m[1].trim().replace(/^['"]|['"]$/g, '') : '';
  };
  return { title: pick('title') || (pick('name') ? `${pick('name')} function` : ''), publish: pick('publish') };
}

export function schedule(root = 'content', today = new Date(Date.now() + 5 * 3600 * 1000).toISOString().slice(0, 10)) {
  const posts = [];
  for (const dir of Object.keys(BASE)) {
    let files = [];
    try {
      files = readdirSync(`${root}/${dir}`).filter((f) => f.endsWith('.mdx'));
    } catch {
      continue;
    }
    for (const f of files) {
      const { title, publish } = front(readFileSync(`${root}/${dir}/${f}`, 'utf8'));
      if (!/^\d{4}-\d{2}-\d{2}/.test(publish)) continue;
      const slug = f.replace(/\.mdx$/, '');
      const at = publish.slice(0, 10);
      posts.push({ title: title || slug, url: `${SITE}${BASE[dir]}/${slug}/`, at, live: at <= today });
    }
  }
  return posts.sort((a, b) => a.at.localeCompare(b.at));
}

if (process.argv[1] && process.argv[1].endsWith('hq-schedule.mjs')) {
  const posts = schedule();
  console.log(`${posts.length} scheduled pages, ${posts.filter((p) => !p.live).length} still to come.`);
  toHq({ event: 'schedule', source: 'explore-excel', site: 'explore_excel', posts }).catch(() => {});
}
