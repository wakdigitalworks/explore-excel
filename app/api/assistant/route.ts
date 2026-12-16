import { NextResponse } from 'next/server';
import { getCloudflareContext } from '@opennextjs/cloudflare';

/**
 * Rate limiting.
 *
 * This in-memory map is a starting point, not a solution — on Cloudflare
 * each edge instance keeps its own copy, so the real limit is higher than
 * the number below. Before this route sees public traffic, move the counter
 * to Cloudflare KV or Durable Objects.
 *
 * Gating this properly matters: an ungated LLM endpoint on a public page is
 * a standing invitation to have your API quota drained by a scraper.
 */
const WINDOW_MS = 60 * 60 * 1000;

/**
 * Five per hour per visitor.
 *
 * Workers AI's free allowance (see MODEL below) covers roughly 150 answers a
 * day across the whole site. Because this counter lives in memory per edge
 * instance rather than globally, the effective limit is higher than the number
 * here, so it is set conservatively: one visitor cannot use up the day.
 */
const MAX_PER_WINDOW = 5;
const hits = new Map<string, { count: number; resetAt: number }>();

function rateLimit(ip: string): { ok: boolean; remaining: number } {
  const now = Date.now();
  const entry = hits.get(ip);

  if (!entry || now > entry.resetAt) {
    hits.set(ip, { count: 1, resetAt: now + WINDOW_MS });
    return { ok: true, remaining: MAX_PER_WINDOW - 1 };
  }

  if (entry.count >= MAX_PER_WINDOW) {
    return { ok: false, remaining: 0 };
  }

  entry.count++;
  return { ok: true, remaining: MAX_PER_WINDOW - entry.count };
}

/**
 * Cloudflare Workers AI, through the Worker's AI binding (wrangler.toml).
 *
 * It needs no API key and runs on the same Cloudflare account as the site.
 * The free plan includes 10,000 neurons a day, reset at 00:00 UTC. One answer
 * here is roughly 400 tokens in and 250 out, about 60 neurons on this model,
 * so the free allowance covers around 150 answers a day. Past that, calls fail
 * until the reset and the page says so; nothing is billed unless the account
 * is moved to the Workers Paid plan.
 *
 * This replaced Google's gemini-2.5-flash-lite, whose calls were failing on the
 * live site (every request returned "unavailable").
 */
const MODEL = '@cf/meta/llama-3.3-70b-instruct-fp8-fast';

interface AiBinding {
  run(model: string, input: Record<string, unknown>): Promise<unknown>;
}

const SYSTEM_PROMPT = `You write Microsoft Excel formulas.

Rules:
- Return ONLY valid JSON, no markdown fences, no preamble.
- Shape: {"formula": string, "explanation": string, "caution": string｜null}
- "formula" starts with = and uses generic ranges like A2:A100 unless the user gives specific cells.
- "explanation" is two or three plain sentences. Assume a competent professional who does not know this particular function. No exclamation marks, no "simply", no "easy".
- "caution" names one real failure mode for this formula (mismatched range sizes, numbers stored as text, version compatibility) or is null if there is nothing worth flagging.
- Prefer modern functions (XLOOKUP, FILTER, TEXTJOIN) but note when they need Excel 365 or 2021.
- If the user pastes a formula and asks what it does, put that formula in "formula" and explain it step by step in "explanation".
- If the user describes an error (#N/A, #VALUE!, #REF! and so on), put a corrected formula in "formula" and say what caused the error in "explanation".
- If the request is not about Excel, set formula to null and say so in explanation.`;

interface AssistantResponse {
  formula: string | null;
  explanation: string;
  caution: string | null;
}

export async function POST(request: Request) {
  const ip =
    request.headers.get('cf-connecting-ip') ??
    request.headers.get('x-forwarded-for')?.split(',')[0].trim() ??
    'unknown';

  const limit = rateLimit(ip);
  if (!limit.ok) {
    return NextResponse.json(
      { error: 'You have reached the hourly limit. Try again later.' },
      { status: 429 }
    );
  }

  let prompt: string;
  try {
    const body = (await request.json()) as { prompt?: unknown };
    prompt = String(body.prompt ?? '').trim();
  } catch {
    return NextResponse.json({ error: 'Invalid request.' }, { status: 400 });
  }

  if (!prompt) {
    return NextResponse.json({ error: 'Describe what you need first.' }, { status: 400 });
  }
  if (prompt.length > 500) {
    return NextResponse.json(
      { error: 'Keep it under 500 characters.' },
      { status: 400 }
    );
  }

  // Bindings live on the Workers env object, never on process.env; see the
  // matching comment in app/api/subscribe/route.ts.
  let ai: AiBinding | undefined;
  try {
    ai = (getCloudflareContext().env as unknown as { AI?: AiBinding }).AI;
  } catch {
    ai = undefined;
  }
  if (!ai) {
    return NextResponse.json(
      { error: 'The assistant is not configured yet.' },
      { status: 503 }
    );
  }

  try {
    let result: unknown;
    try {
      result = await ai.run(MODEL, {
        messages: [
          { role: 'system', content: SYSTEM_PROMPT },
          { role: 'user', content: prompt },
        ],
        temperature: 0.2,
        max_tokens: 700,
      });
    } catch (err) {
      // The daily free allowance is the likeliest cause; log for the dashboard.
      console.error('assistant: Workers AI call failed', err);
      return NextResponse.json(
        { error: 'The assistant is busy or has used today\'s free allowance. Try again later.' },
        { status: 503 }
      );
    }

    const raw = (result as { response?: unknown })?.response;
    const text = typeof raw === 'string' ? raw : JSON.stringify(raw ?? '');
    const parsed = parseAnswer(text);
    if (!parsed) {
      return NextResponse.json(
        { error: 'Could not read the response. Try rephrasing.' },
        { status: 502 }
      );
    }

    return NextResponse.json({ ...parsed, remaining: limit.remaining });
  } catch {
    return NextResponse.json({ error: 'Something went wrong.' }, { status: 500 });
  }
}

/**
 * The model is told to answer in bare JSON, but open models sometimes wrap it
 * in a code fence or a sentence. Take the outermost {...} and check its shape.
 */
function parseAnswer(text: string): AssistantResponse | null {
  const start = text.indexOf('{');
  const end = text.lastIndexOf('}');
  if (start === -1 || end <= start) return null;
  try {
    const data = JSON.parse(text.slice(start, end + 1)) as Record<string, unknown>;
    if (typeof data.explanation !== 'string' || !data.explanation.trim()) return null;
    const formula = typeof data.formula === 'string' && data.formula.trim() ? data.formula.trim() : null;
    const caution = typeof data.caution === 'string' && data.caution.trim() ? data.caution.trim() : null;
    return { formula, explanation: data.explanation.trim(), caution };
  } catch {
    return null;
  }
}
