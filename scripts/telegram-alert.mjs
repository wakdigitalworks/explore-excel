// Telegram alerts for the deploy and scheduled-publish workflows.
//
// Sends a message when:
//   - a scheduled publishing day puts pages live (with each page's title, link and
//     whether it already answers on exploreexcel.com),
//   - a deploy run by hand succeeds (use this as a test),
//   - any deploy or scheduled-publish run fails or is cancelled.
// An ordinary deploy after a merge that succeeds sends nothing.
//
// Off until the TELEGRAM_BOT_TOKEN and TELEGRAM_CHAT_ID repository secrets exist.
// Optional TELEGRAM_TOPIC_ID posts into one Topics tab of a group (message_thread_id);
// if that topic is wrong or deleted, the message is sent again without it, so it lands
// in the group's General tab. This script never fails a run: any problem is only logged.
//
// Inputs (environment):
//   EX_STATUS     job.status: success, failure or cancelled
//   EX_EVENT      github.event_name: push, workflow_dispatch or schedule
//   EX_WORKFLOW   deploy or scheduled-publish
//   EX_PAGES      scheduled pages, comma separated, as dir/slug (blog/x, formulas/y, guides/z)
//   EX_RUN_URL    link to this run's log
//
// Usage: node scripts/telegram-alert.mjs

import { readFileSync } from 'node:fs';

const SITE = 'https://exploreexcel.com';
const BASE = { blog: '/blog', formulas: '/formulas', guides: '/learn' };

const env = (k) => (process.env[k] || '').trim();

function pageUrl(page) {
  const [dir, slug] = page.split('/');
  return `${SITE}${BASE[dir] || `/${dir}`}/${slug}/`;
}

function pageTitle(page) {
  const [dir, slug] = page.split('/');
  try {
    const text = readFileSync(`content/${dir}/${slug}.mdx`, 'utf8');
    const front = text.split(/^---\s*$/m)[1] || '';
    const pick = (key) => {
      const m = front.match(new RegExp(`^${key}:\\s*(.+)$`, 'm'));
      return m ? m[1].trim().replace(/^['"]|['"]$/g, '') : '';
    };
    const title = pick('title');
    if (title) return title;
    const name = pick('name');
    if (name) return `${name} function`;
  } catch {
    // fall through to the slug
  }
  return slug || page;
}

async function isLive(url) {
  // The deploy has just finished; give Cloudflare a minute to serve the new version.
  for (let i = 0; i < 6; i++) {
    try {
      const r = await fetch(url, { redirect: 'follow', signal: AbortSignal.timeout(20000) });
      if (r.status === 200) return true;
    } catch {
      // try again
    }
    await new Promise((done) => setTimeout(done, 10000));
  }
  return false;
}

function pkTime() {
  const d = new Date(Date.now() + 5 * 3600 * 1000);
  const days = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const p = (n) => String(n).padStart(2, '0');
  return `${days[d.getUTCDay()]} ${p(d.getUTCDate())} ${months[d.getUTCMonth()]} ${d.getUTCFullYear()}, ` +
    `${p(d.getUTCHours())}:${p(d.getUTCMinutes())} PKT`;
}

async function buildMessage() {
  const status = env('EX_STATUS');
  const event = env('EX_EVENT');
  const workflow = env('EX_WORKFLOW') || 'deploy';
  const run = env('EX_RUN_URL');
  const pages = env('EX_PAGES').split(',').map((s) => s.trim()).filter(Boolean);
  const when = pkTime();

  if (status === 'success' && workflow === 'deploy' && pages.length) {
    const lines = ['Explore Excel: published on schedule', when, ''];
    for (const page of pages) {
      const url = pageUrl(page);
      const live = await isLive(url);
      lines.push(pageTitle(page), url + (live ? '' : '  (not answering yet, check it)'), '');
    }
    return lines;
  }
  if (status === 'success' && workflow === 'deploy' && event === 'workflow_dispatch') {
    return ['Explore Excel: deploy run by hand succeeded', when, '', 'Telegram alerts are working.'];
  }
  if (status === 'failure' || status === 'cancelled') {
    let what = 'a deploy';
    if (workflow === 'scheduled-publish') what = 'the scheduled publishing check';
    else if (pages.length) what = 'the scheduled publishing deploy';
    else if (event === 'push') what = 'the deploy after a merge';
    else if (event === 'workflow_dispatch') what = 'a deploy run by hand';
    const word = status === 'cancelled' ? 'was CANCELLED' : 'FAILED';
    const lines = [`Explore Excel: ${what} ${word}`, when, ''];
    if (pages.length) {
      lines.push('Pages due and not live yet:', ...pages.map((p) => `- ${pageTitle(p)}`), '');
    }
    lines.push('The live site stays as it was. See what failed:', run);
    return lines;
  }
  console.log(`No Telegram message for status=${status} event=${event} workflow=${workflow}.`);
  return null;
}

async function send(token, fields) {
  const r = await fetch(`https://api.telegram.org/bot${token}/sendMessage`, {
    method: 'POST',
    body: new URLSearchParams(fields),
    signal: AbortSignal.timeout(20000),
  });
  if (!r.ok) throw new Error(`HTTP ${r.status}`);
  const data = await r.json().catch(() => ({}));
  return data && data.result ? data.result : null;
}

// A copy for the WAK HQ dashboard's feed (Explore Excel tab). Off until the HQ_INGEST_TOKEN secret is set.
export async function toHq(body) {
  const key = env('HQ_INGEST_TOKEN');
  if (!key) return false;
  try {
    const r = await fetch(env('HQ_INGEST_URL') || 'https://hq.numexer.com/ingest', {
      method: 'POST',
      headers: { Authorization: `Bearer ${key}`, 'Content-Type': 'application/json' },
      body: JSON.stringify(body),
      signal: AbortSignal.timeout(10000),
    });
    console.log(r.ok ? 'Copy sent to WAK HQ.' : `WAK HQ copy not accepted: HTTP ${r.status}`);
    return r.ok;
  } catch (err) {
    console.log('WAK HQ copy not sent:', (err && err.name) || 'error');
    return false;
  }
}

const escHtml = (t) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

async function main() {
  const token = env('TELEGRAM_BOT_TOKEN');
  const chat = env('TELEGRAM_CHAT_ID');
  if ((!token || !chat) && !env('HQ_INGEST_TOKEN')) {
    console.log('Telegram alerts are off: add the TELEGRAM_BOT_TOKEN and TELEGRAM_CHAT_ID secrets to turn them on.');
    return;
  }
  const lines = await buildMessage();
  if (!lines) return;
  const text = lines.join('\n').trim();
  const sent = token && chat ? await sendTelegram(token, chat, text) : null;
  await toHq({
    event: 'send', source: 'explore-excel', agent: 'explore_excel_deploy', channel: 'explore_excel',
    chat_id: sent && sent.chat ? String(sent.chat.id) : '', message_id: sent ? sent.message_id : null,
    text: escHtml(text), run_url: env('EX_RUN_URL'), sent_at: Math.floor(Date.now() / 1000),
  });
}

async function sendTelegram(token, chat, text) {
  const msg = { chat_id: chat, text, disable_web_page_preview: 'true' };
  const topic = env('TELEGRAM_TOPIC_ID');
  const tries = topic ? [{ ...msg, message_thread_id: topic }, msg] : [msg];
  for (let i = 0; i < tries.length; i++) {
    try {
      const result = await send(token, tries[i]);
      console.log('Telegram message sent' + (tries[i].message_thread_id ? ' to the topic.' : '.'));
      return result;
    } catch (err) {
      // Never print the token; the error names only the status.
      console.log('Telegram message not sent:', err && err.name === 'Error' ? err.message : (err && err.name) || 'error');
      if (i + 1 < tries.length) console.log('Trying again without TELEGRAM_TOPIC_ID (the topic may be wrong or deleted).');
    }
  }
  return null;
}

if (process.argv[1] && process.argv[1].endsWith('telegram-alert.mjs')) {
  main().catch((err) => {
    console.log('Telegram alert skipped:', (err && err.name) || 'error');
  });
}
