/**
 * Bundles every MDX content file into a single generated TypeScript module.
 *
 * Why this exists: lib/content.ts and lib/articles.ts used to read .mdx files
 * from disk with `fs.readFileSync` at request time. That works in local dev
 * and in `next build`, because both run in a real Node.js process with real
 * disk access. It does not work once the site is deployed to Cloudflare
 * Workers — the Workers runtime has no reliable access to arbitrary project
 * files at request time, so every lookup silently failed and every formula,
 * guide and blog page 404'd, while pages backed by plain data (templates)
 * worked fine.
 *
 * The fix is to remove the runtime dependency on the filesystem entirely.
 * This script runs once, before the Next.js build, reads every .mdx file
 * with real Node fs (safe here — this script only ever runs on a real
 * machine, never inside a Worker), and writes out plain JavaScript objects
 * containing everything content.ts and articles.ts need. Those modules then
 * import the generated data instead of touching disk, so there is nothing
 * left that can fail differently in one environment than another.
 */

const fs = require('fs');
const path = require('path');
const matter = require('gray-matter');

const ROOT = path.join(__dirname, '..');
const OUT_FILE = path.join(ROOT, 'lib', 'content-data.generated.ts');

/**
 * YAML treats " #" as the start of a comment, so an unquoted value such as
 *   body: This returns #VALUE!. Check the ranges.
 * is silently cut to "This returns". Excel error names (#N/A, #VALUE!,
 * #NAME?) appear all over this site's content, and twenty formula pages
 * once lost the rest of a sentence this way. Fail the build instead, with
 * the file and line, so the value gets quoted.
 */
function checkUnquotedHash(file, raw) {
  const fm = raw.match(/^---\n([\s\S]*?)\n---/);
  if (!fm) return;
  fm[1].split('\n').forEach((line, i) => {
    const m = line.match(/^\s*(?:- )?[A-Za-z_]\w*:[ \t]+(.*)$/);
    const value = m ? m[1] : null;
    if (value && /\s#/.test(value) && !/^['"\[{|>]/.test(value)) {
      throw new Error(
        `${file}:${i + 2}: unquoted value contains " #", which YAML reads as a comment. Wrap the value in single quotes.`
      );
    }
  });
}

function readDir(dir) {
  const full = path.join(ROOT, 'content', dir);
  if (!fs.existsSync(full)) return [];
  return fs
    .readdirSync(full)
    .filter((f) => f.endsWith('.mdx'))
    .map((file) => {
      const raw = fs.readFileSync(path.join(full, file), 'utf8');
      checkUnquotedHash(path.join('content', dir, file), raw);
      const { data, content } = matter(raw);
      return { slug: file.replace(/\.mdx$/, ''), data, body: content };
    });
}

// ---------------------------------------------------------------------------
// Scheduled publishing
//
// Any .mdx file can carry `publish: YYYY-MM-DD` in its frontmatter. Until that
// date (in Pakistan time, Asia/Karachi), the page is left out of the build
// completely: no page, no blog list entry, no sitemap entry, no search result,
// and its address returns "page not found". On or after the date it is
// included like any other page. Files with no `publish` date are always live.
//
// .github/workflows/scheduled-publish.yml rebuilds and deploys the site on
// publishing days, so a scheduled page goes live without anyone merging.
//
// PUBLISH_AS_OF=YYYY-MM-DD overrides "today", to preview a future build:
//   PUBLISH_AS_OF=2027-01-12 npm run build
// ---------------------------------------------------------------------------

const DATE_RE = /^\d{4}-\d{2}-\d{2}$/;

function todayInPakistan() {
  // en-CA formats as YYYY-MM-DD.
  return new Intl.DateTimeFormat('en-CA', {
    timeZone: 'Asia/Karachi',
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
  }).format(new Date());
}

const AS_OF = process.env.PUBLISH_AS_OF || todayInPakistan();
if (!DATE_RE.test(AS_OF)) {
  throw new Error(`PUBLISH_AS_OF must be YYYY-MM-DD, got "${AS_OF}"`);
}

// gray-matter turns an unquoted 2026-12-22 into a Date; accept both forms.
function publishDate(item, dir) {
  const v = item.data.publish;
  if (v === undefined || v === null || v === '') return null;
  const s = v instanceof Date ? v.toISOString().slice(0, 10) : String(v);
  if (!DATE_RE.test(s) || Number.isNaN(new Date(s).getTime())) {
    // Fails the build, so the pull request check stops a mistyped date.
    throw new Error(`content/${dir}/${item.slug}.mdx: publish must be YYYY-MM-DD, got "${s}"`);
  }
  return s;
}

function schedule(items, dir) {
  const live = [];
  const hidden = [];
  for (const item of items) {
    const when = publishDate(item, dir);
    if (when && when > AS_OF) {
      hidden.push({ slug: item.slug, when });
      continue;
    }
    if (when) {
      // A scheduled page counts as new on its publish day, so it sorts to the
      // top of the blog list and the sitemap shows the right date.
      const updated = item.data.updated instanceof Date
        ? item.data.updated.toISOString().slice(0, 10)
        : String(item.data.updated ?? '');
      if (!updated || updated < when) item.data.updated = when;
      item.data.publish = when;
    }
    live.push(item);
  }
  return { live, hidden };
}

const formulaSet = schedule(readDir('formulas'), 'formulas');
const guideSet = schedule(readDir('guides'), 'guides');
const blogSet = schedule(readDir('blog'), 'blog');

// Links from live pages to pages that are not out yet show as plain text until
// the target goes live, so readers never land on "page not found".
const hiddenPaths = new Set([
  ...formulaSet.hidden.map((h) => `/formulas/${h.slug}/`),
  ...guideSet.hidden.map((h) => `/learn/${h.slug}/`),
  ...blogSet.hidden.map((h) => `/blog/${h.slug}/`),
]);
const hiddenFormulas = new Set(formulaSet.hidden.map((h) => h.slug.toLowerCase()));

function unlinkHidden(item) {
  item.body = item.body.replace(/\[([^\]]+)\]\((\/[^)\s]*)\)/g, (m, text, href) => {
    const clean = href.split('#')[0];
    const withSlash = clean.endsWith('/') ? clean : clean + '/';
    return hiddenPaths.has(withSlash) ? text : m;
  });
  if (Array.isArray(item.data.related) && hiddenFormulas.size) {
    item.data.related = item.data.related.filter(
      (r) => !hiddenFormulas.has(String(r).toLowerCase().replace(/\./g, '-'))
    );
  }
  return item;
}

const formulas = formulaSet.live.map(unlinkHidden);
const guides = guideSet.live.map(unlinkHidden);
const blog = blogSet.live.map(unlinkHidden);
const scheduled = [...formulaSet.hidden, ...guideSet.hidden, ...blogSet.hidden];

const banner =
  '// GENERATED FILE — do not edit by hand.\n' +
  '// Produced by scripts/build-content.js from the .mdx files in content/.\n' +
  '// Run `npm run build` (which runs this automatically) after editing any\n' +
  '// .mdx file to regenerate this.\n\n';

const body =
  `export const FORMULAS = ${JSON.stringify(formulas, null, 2)} as const;\n\n` +
  `export const GUIDES = ${JSON.stringify(guides, null, 2)} as const;\n\n` +
  `export const BLOG_POSTS = ${JSON.stringify(blog, null, 2)} as const;\n`;

fs.writeFileSync(OUT_FILE, banner + body);

console.log(
  `Bundled content: ${formulas.length} formulas, ${guides.length} guides, ${blog.length} blog posts -> lib/content-data.generated.ts`
);
console.log(
  `Publishing as of ${AS_OF} (Pakistan time). Scheduled for later: ${
    scheduled.length
      ? scheduled.sort((a, b) => a.when.localeCompare(b.when)).map((h) => `${h.slug} (${h.when})`).join(', ')
      : 'none'
  }`
);
