import { NextResponse } from 'next/server';
import { getCloudflareContext } from '@opennextjs/cloudflare';
import { checkFormula } from '@/lib/formula-check';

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
 * Workers AI's free allowance (see MODELS below) covers roughly 100 answers a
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
 * The free plan includes 10,000 neurons a day, reset at 00:00 UTC. Past that,
 * calls fail until the reset and the page says so; nothing is billed unless
 * the account is moved to the Workers Paid plan.
 *
 * The first model is OpenAI's open-weight gpt-oss-120b. It reasons before it
 * answers, which is what Excel syntax needs: Llama 3.3 70B, used before it,
 * returned formulas that Excel rejects (an XLOOKUP with a VLOOKUP-style column
 * number, a criteria string with a stray quote). One answer is roughly 1,000
 * tokens in and 800 out, about 85 neurons, so the free allowance covers around
 * 100 answers a day.
 *
 * The second model is only a fallback for when the first cannot be reached or
 * returns nothing readable. Every formula from either one goes through
 * checkFormula() before it is shown.
 */
const MODELS = [
  '@cf/openai/gpt-oss-120b',
  '@cf/meta/llama-3.3-70b-instruct-fp8-fast',
] as const;

interface AiBinding {
  run(model: string, input: Record<string, unknown>): Promise<unknown>;
}

const SYSTEM_PROMPT = `You write Microsoft Excel formulas for finance and business users. Every formula you return must be one that Excel accepts exactly as written.

Answer format:
- Return ONLY valid JSON, no markdown fences, no preamble.
- Shape: {"formula": string|null, "explanation": string, "caution": string|null}
- "formula" starts with = and uses generic ranges like A2:A100 unless the user gives specific cells. Use commas between arguments.
- "explanation" is two to four plain sentences. Say which column holds what. Assume a competent professional who does not know this particular function. No exclamation marks, no "simply", no "easy".
- "caution" names one real failure mode for this formula, or is null if there is nothing worth flagging.

Syntax that must be exact:
- XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode]). lookup_array and return_array are ranges of the same size. There is no column number and no TRUE/FALSE match argument. Example: =XLOOKUP(F2, A2:A100, C2:C100, "Not found")
- VLOOKUP(lookup_value, table_array, col_index_num, FALSE). Always FALSE for an exact match. The lookup column must be the first column of table_array.
- INDEX(return_range, MATCH(lookup_value, lookup_range, 0)) works in every Excel version.
- SUMIFS(sum_range, criteria_range1, criteria1, ...) puts the range to add FIRST. COUNTIFS(criteria_range1, criteria1, ...) has no sum range.
- A criteria with an operator is ONE quoted string: ">30", "<>Paid", "<="&F1, "<"&TODAY()-30. Never write "">30" or ">"30.
- Text in a formula is in double quotes. A quote inside text is doubled: "He said ""yes""".
- Dates: compare against TODAY() or a date cell, never a typed date string. EOMONTH(start_date, months) returns a month end.
- Prefer XLOOKUP, FILTER, UNIQUE and TEXTJOIN for Excel 365 and 2021, and say so in "caution" when the file may be opened in an older version.

Reasoning about the task:
- Work out what the data looks like first. "Days overdue" usually means a due date column compared with TODAY(), not a ready-made number. Unless the user says the days are already calculated, build the formula from the due date, and say which column is the due date.
- If the user pastes a formula and asks what it does, put their formula in "formula" unchanged and explain it step by step in "explanation".
- If the user describes an error, give the usual causes in "explanation" and a formula that avoids them in "formula". For a lookup returning #N/A when the value seems to be there, the causes are almost always a number stored as text in one list and a real number in the other, or extra spaces; say how to check (ISNUMBER, LEN) and give an exact-match formula that handles it, for example with TRIM.
- If the request is not about Excel, set formula to null and say so in explanation.

Examples:
Request: Count how many invoices are more than 30 days overdue
{"formula": "=COUNTIFS(B2:B100, \\"<\\"&TODAY()-30, C2:C100, \\"<>Paid\\")", "explanation": "Column B holds each invoice's due date and column C its status. The formula counts rows whose due date is more than 30 days before today and that are not marked Paid. If you have no status column, drop the last two arguments.", "caution": "Due dates typed as text are not counted. Check them with ISNUMBER."}

Request: Look up a price by product code and show a message if not found
{"formula": "=XLOOKUP(F2, A2:A100, C2:C100, \\"Not found\\")", "explanation": "F2 is the code to find, column A holds the product codes and column C the prices. XLOOKUP returns the price on the matching row, or the text Not found when the code is missing.", "caution": "XLOOKUP needs Excel 365 or 2021. For older versions use =IFERROR(INDEX(C2:C100, MATCH(F2, A2:A100, 0)), \\"Not found\\")."}`;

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
    const messages: Message[] = [
      { role: 'system', content: SYSTEM_PROMPT },
      { role: 'user', content: prompt },
    ];

    const first = await ask(ai, messages);
    if (first.kind === 'failed') {
      return NextResponse.json(
        { error: 'The assistant is busy or has used today\'s free allowance. Try again later.' },
        { status: 503 }
      );
    }
    if (first.kind === 'unreadable') {
      return NextResponse.json(
        { error: 'Could not read the response. Try rephrasing.' },
        { status: 502 }
      );
    }

    let answer = first.answer;
    let problem = answer.formula ? checkFormula(answer.formula) : null;

    // One correction round: tell the model what is wrong with its formula and
    // ask again, on the same model that answered. A formula that still fails
    // the check is never shown.
    if (problem) {
      const retry = await ask(
        ai,
        [
          ...messages,
          { role: 'assistant', content: JSON.stringify(answer) },
          {
            role: 'user',
            content: `Excel will reject that formula: ${problem}. Return the corrected answer as the same JSON shape.`,
          },
        ],
        first.model
      );
      if (retry.kind === 'ok') {
        answer = retry.answer;
        problem = answer.formula ? checkFormula(answer.formula) : null;
      }
      if (problem) {
        console.error('assistant: formula failed the check twice', problem);
        return NextResponse.json(
          {
            error:
              'The assistant could not produce a formula it was confident in. Try describing the columns, for example "dates in column B".',
          },
          { status: 422 }
        );
      }
    }

    return NextResponse.json({ ...answer, remaining: limit.remaining });
  } catch {
    return NextResponse.json({ error: 'Something went wrong.' }, { status: 500 });
  }
}

interface Message {
  role: 'system' | 'user' | 'assistant';
  content: string;
}

type AskResult =
  | { kind: 'ok'; answer: AssistantResponse; model: string }
  | { kind: 'unreadable' }
  | { kind: 'failed' };

/**
 * Try each model in turn (or only `onlyModel`) until one returns an answer in
 * the expected shape. 'failed' means no model could be called at all, which is
 * almost always the daily free allowance; 'unreadable' means a model answered
 * but not in a shape we could use.
 */
async function ask(ai: AiBinding, messages: Message[], onlyModel?: string): Promise<AskResult> {
  const models = onlyModel ? [onlyModel] : MODELS;
  let anyAnswered = false;

  for (const model of models) {
    let result: unknown;
    try {
      result = await ai.run(model, { messages, temperature: 0.2, max_tokens: 2000 });
    } catch (err) {
      console.error(`assistant: Workers AI call to ${model} failed`, err);
      continue;
    }
    anyAnswered = true;
    const answer = parseAnswer(extractText(result));
    if (answer) return { kind: 'ok', answer, model };
    console.error(`assistant: unreadable answer from ${model}`);
  }

  return anyAnswered ? { kind: 'unreadable' } : { kind: 'failed' };
}

/**
 * Workers AI models do not all answer in the same shape. Llama returns
 * { response: string }; the gpt-oss models can return an OpenAI-style
 * { choices: [{ message: { content } }] } or a Responses-style
 * { output: [{ type: 'message', content: [{ type: 'output_text', text }] }] }.
 * Reasoning text is never taken, only the final answer.
 */
function extractText(result: unknown): string {
  if (typeof result === 'string') return result;
  if (!result || typeof result !== 'object') return '';
  const r = result as Record<string, unknown>;

  if (typeof r.response === 'string') return r.response;
  if (r.response && typeof r.response === 'object') return JSON.stringify(r.response);
  if (typeof r.output_text === 'string') return r.output_text;

  const choices = r.choices as { message?: { content?: unknown } }[] | undefined;
  const content = choices?.[0]?.message?.content;
  if (typeof content === 'string') return content;

  if (Array.isArray(r.output)) {
    const parts: string[] = [];
    for (const item of r.output as { type?: string; content?: unknown }[]) {
      if (item?.type !== 'message' || !Array.isArray(item.content)) continue;
      for (const c of item.content as { type?: string; text?: unknown }[]) {
        if (c?.type === 'output_text' && typeof c.text === 'string') parts.push(c.text);
      }
    }
    if (parts.length) return parts.join('');
  }

  return '';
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
