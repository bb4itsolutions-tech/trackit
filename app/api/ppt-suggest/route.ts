import { NextRequest, NextResponse } from 'next/server';
import { createClient } from '@supabase/supabase-js';
import { formatPptHeadline } from '@/lib/pptFormat';

const GEMINI_MODELS = ['gemini-2.5-flash', 'gemini-2.0-flash'];

async function verifyAuthenticatedUser(req: NextRequest): Promise<boolean> {
  const auth = req.headers.get('authorization') || '';
  const token = auth.startsWith('Bearer ') ? auth.slice(7).trim() : '';
  const url = process.env.NEXT_PUBLIC_SUPABASE_URL;
  const anonKey =
    process.env.NEXT_PUBLIC_SUPABASE_PUBLISHABLE_KEY ||
    process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY;

  if (!url || !anonKey) return true; // Local/unconfigured fallback
  if (!token) return false;

  const client = createClient(url, anonKey, {
    auth: { persistSession: false, autoRefreshToken: false },
  });
  const { data, error } = await client.auth.getUser(token);
  return !error && Boolean(data?.user);
}

async function callGemini(prompt: string): Promise<{ text: string | null; error?: string }> {
  const apiKey = process.env.GEMINI_API_KEY?.trim();
  if (!apiKey) return { text: null, error: 'GEMINI_API_KEY is not configured' };

  let lastError = '';
  for (const model of GEMINI_MODELS) {
    try {
      const generationConfig: Record<string, unknown> = {
        temperature: 0.2,
        maxOutputTokens: 512,
      };
      // Disable hidden thinking tokens on 2.5-flash so output is fast and never truncated
      if (model.startsWith('gemini-2.5')) {
        generationConfig.thinkingConfig = { thinkingBudget: 0 };
      }

      const res = await fetch(
        `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${encodeURIComponent(apiKey)}`,
        {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            contents: [{ parts: [{ text: prompt }] }],
            generationConfig,
          }),
        }
      );

      if (!res.ok) {
        const errBody = await res.text();
        lastError = `${model} (${res.status}): ${errBody.slice(0, 160)}`;
        continue;
      }

      const json = await res.json();
      const parts = json?.candidates?.[0]?.content?.parts;
      const text = Array.isArray(parts)
        ? parts
            .filter((p: any) => typeof p?.text === 'string' && !p?.thought)
            .map((p: any) => p.text)
            .join('\n')
            .trim()
        : '';

      if (text) return { text };
      lastError = `${model} returned empty output`;
    } catch (err: any) {
      lastError = `${model}: ${err?.message || 'network error'}`;
    }
  }

  return { text: null, error: lastError || 'Gemini request failed' };
}

function cleanSingleLine(text: string): string {
  const firstLine = text.split(/\r?\n/).map((l) => l.trim()).find(Boolean) || '';
  return firstLine
    .replace(/^[-•o*\d.)\s]+/, '')
    .replace(/^["'`]+|["'`]+$/g, '')
    .replace(/\s*[-–—]\s*\d{1,3}\s*%?\s*$/, '')
    .replace(/\.+$/, '')
    .replace(/\s+/g, ' ')
    .trim();
}

export async function POST(req: NextRequest) {
  try {
    const isAuthed = await verifyAuthenticatedUser(req);
    if (!isAuthed) {
      return NextResponse.json({ error: 'Authentication required.' }, { status: 401 });
    }

    const body = await req.json();
    const type = body.type === 'valueadds' ? 'valueadds' : 'headline';

    if (type === 'headline') {
      const title = String(body.title || '').trim();
      const detail = String(body.detail || '').trim();
      const workstream = String(body.workstream || '').trim();
      const previousPptTitle = String(body.previousPptTitle || '').trim();
      const status =
        body.status === 'Completed' ? 'Completed' : body.status === 'Blocked' ? 'Blocked' : 'InProgress';

      if (!title) {
        return NextResponse.json({ error: 'Task title is required.' }, { status: 400 });
      }

      const contextLines = [
        `Ticket Title: "${title}"`,
        detail ? `Task Notes: "${detail}"` : null,
        workstream ? `Workstream: ${workstream}` : null,
        previousPptTitle ? `Previous Week PPT Wording (keep consistent if same deliverable): "${previousPptTitle}"` : null,
        `Status: ${status}`,
      ].filter(Boolean);

      const prompt = [
        'You rewrite internal engineering task titles into crisp, client-facing executive bullets for the TGS weekly PowerPoint update.',
        '',
        'Strict Rules:',
        '1. Output ONLY the single rewritten bullet text — no quotes, no bullet symbols, no percentages, no trailing period, no explanations.',
        '2. Length: 6 to 14 words. Clear, specific, executive-ready English.',
        '3. Verb tense:',
        '   - If Status is InProgress or Blocked: start with a present-progressive verb (-ing) such as "Migrating", "Enhancing", "Pointing", "Creating", "Upgrading", "Developing" (or preserve an established noun phrase if Previous Week PPT Wording uses one).',
        '   - If Status is Completed: start with a past-tense action verb such as "Migrated", "Enhanced", "Upgraded", "Created", "Resolved", "Implemented".',
        '4. Standardize cloud & domain terms: "GCP" (never "Google"), "AWS", "S3", "MDIO", "EBCDIC", "LLM", "GIS", "UI", "API", "SPA".',
        '5. Remove internal prefixes like "Exxon:", "Implementation:", "Bug:", "Task:", ticket IDs, or person names.',
        '6. Stay strictly faithful to the ticket — NEVER invent features, metrics, or components not mentioned in the input.',
        '7. If "Previous Week PPT Wording" is provided, keep the exact same phrasing and only adjust tense/clarity as needed.',
        '',
        'Reference Examples from TGS Executive Slides:',
        '- Ticket: "Exxon: Apply ingestion UI attribute edits to the DB and the MDIO header" | Status: Completed -> Enhanced ingestion to patch headers directly in MDIO file instead of full re-ingestion',
        '- Ticket: "Move EBCDIC Scanner from Google to AWS" | Status: InProgress -> Migrating EBCDIC header scan LLM from GCP to AWS',
        '- Ticket: "Point AWS test case data to the pipelines" | Status: InProgress -> Pointing AWS test case data to pipelines',
        '- Ticket: "Enhancing the Ingestion UI to show the priority column for jobs in progress" | Status: InProgress -> Enhancing Ingestion UI to display priority column for active jobs',
        '- Ticket: "Implementation: Migrate 4C & FMB Map Services SPA Applications to AWS" | Status: InProgress -> Migrating 4C and FMB applications to AWS',
        '- Ticket: "NES AWS Migration" | Status: InProgress -> Obs-data Migration from GCP to S3',
        '- Ticket: "Upgrade MDIO version to latest" | Status: Completed -> Upgraded MDIO version to latest',
        '',
        ...contextLines,
        'Rewritten PPT Bullet:',
      ].join('\n');

      const { text: aiText, error: aiError } = await callGemini(prompt);
      const cleanedAi = aiText ? cleanSingleLine(aiText) : '';
      const suggestion = cleanedAi || formatPptHeadline(title, status, previousPptTitle || null);

      return NextResponse.json({
        suggestion,
        usedAi: Boolean(cleanedAi),
        note: cleanedAi ? undefined : aiError,
      });
    }

    // type === 'valueadds'
    const tasks = Array.isArray(body.tasks) ? body.tasks : [];
    if (tasks.length === 0) {
      return NextResponse.json({ suggestion: 'NA', usedAi: false });
    }

    const taskListText = tasks
      .map((t: any) => {
        const ws = t.workstream ? `[${t.workstream}] ` : '';
        const pct = typeof t.percent_complete === 'number' ? ` (${t.percent_complete}%)` : '';
        const detail = t.detail ? ` — Notes: ${t.detail}` : '';
        return `- ${ws}[${t.status}${pct}] ${t.title}${detail}`;
      })
      .join('\n');

    const prompt = [
      'You are writing the "Value Adds" section (1 to 3 concise executive bullets) for the TGS Weekly ValueAdds PowerPoint slide.',
      '',
      'Strict Rules:',
      '1. Highlight ONLY genuine client-visible value: performance/speed improvements, cloud migration milestones (e.g. GCP to AWS/S3), automation, operational visibility/UX improvements, cost/reliability gains, or completed enhancements.',
      '2. NEVER invent, guess, or fabricate numbers, percentages, or timings (such as "~90%" or "27 min -> 3 min") unless those exact figures appear in the task list below.',
      '3. If the tasks are purely routine maintenance or early-stage work (<30%) with no meaningful client value-add to highlight yet, reply with EXACTLY: NA',
      '4. Otherwise output 1 to 3 plain lines (one value-add per line, NO bullet characters, NO numbering, NO markdown, NO intro text).',
      '5. Keep each line crisp (10–20 words), executive-ready, and grounded strictly in the provided tasks.',
      '',
      'Good Style Examples (notice how impact is stated cleanly without inventing metrics):',
      'Enabled priority visibility for in-progress jobs in the Ingestion UI, improving operator tracking and triage.',
      'Advanced cloud migration of EBCDIC header scan LLM and test pipelines to AWS, reducing GCP dependency.',
      'Streamlined MDIO header updates via in-place patching instead of full re-ingestion.',
      '',
      'This Week Tasks:',
      taskListText,
      '',
      'Value Adds:',
    ].join('\n');

    const { text: aiText, error: aiError } = await callGemini(prompt);
    if (aiText) {
      const lines = aiText
        .split(/\r?\n/)
        .map((l) => l.replace(/^[-•o*\d.)\s]+/, '').replace(/^["']|["']$/g, '').trim())
        .filter(Boolean);

      if (lines.length === 0 || (lines.length === 1 && /^n\/?a\.?$/i.test(lines[0]))) {
        return NextResponse.json({ suggestion: 'NA', usedAi: true });
      }
      return NextResponse.json({
        suggestion: lines.slice(0, 3).join('\n'),
        usedAi: true,
      });
    }

    // Rule-based fallback when GEMINI_API_KEY is not set or Gemini is unreachable:
    // Only surface Completed tasks as ValueAdds; otherwise return NA (never copy last week's ValueAdds)
    const completed = tasks.filter((t: any) => t.status === 'Completed');
    const fallback =
      completed.length > 0
        ? completed.slice(0, 2).map((t: any) => formatPptHeadline(t.title, 'Completed')).join('\n')
        : 'NA';

    return NextResponse.json({
      suggestion: fallback,
      usedAi: false,
      note: aiError,
    });
  } catch (err: any) {
    return NextResponse.json({ error: err?.message || 'Suggestion failed' }, { status: 500 });
  }
}
