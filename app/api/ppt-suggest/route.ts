import { NextRequest, NextResponse } from 'next/server';
import { formatPptHeadline } from '@/lib/pptFormat';

async function callGemini(prompt: string): Promise<string | null> {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) return null;

  const res = await fetch(
    `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=${encodeURIComponent(apiKey)}`,
    {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        contents: [{ parts: [{ text: prompt }] }],
        generationConfig: { temperature: 0.2, maxOutputTokens: 256 },
      }),
    }
  );

  if (!res.ok) {
    const errText = await res.text();
    throw new Error(`Gemini API error (${res.status}): ${errText}`);
  }

  const json = await res.json();
  const text = json?.candidates?.[0]?.content?.parts?.[0]?.text;
  return typeof text === 'string' ? text.trim() : null;
}

export async function POST(req: NextRequest) {
  try {
    const body = await req.json();
    const type = body.type === 'valueadds' ? 'valueadds' : 'headline';

    if (type === 'headline') {
      const title = String(body.title || '').trim();
      const status = body.status === 'Completed' ? 'Completed' : body.status === 'Blocked' ? 'Blocked' : 'InProgress';
      if (!title) {
        return NextResponse.json({ error: 'Task title is required.' }, { status: 400 });
      }

      const prompt = [
        'Rewrite the engineering ticket title into a single concise client-facing bullet for a weekly executive PowerPoint slide.',
        'Rules:',
        '- Return ONLY the rewritten line, no quotes, no bullet symbol, no percentage, no trailing period.',
        '- Use standard cloud/engineering terms: "GCP" instead of "Google", "AWS", "S3", "MDIO", "EBCDIC", "LLM", "GIS", "UI".',
        '- If Status is InProgress or Blocked: start with a present-progressive verb (-ing) like "Migrating...", "Pointing...", "Enhancing...", "Upgrading...".',
        '- If Status is Completed: start with a past-tense verb like "Enhanced...", "Upgraded...", "Migrated...", "Fixed...".',
        '- Keep it short (6-14 words), natural, and free of internal prefixes like "Exxon:" or "Implementation:".',
        '',
        'Examples:',
        'Ticket: "Exxon: Apply ingestion UI attribute edits to the DB and the MDIO header" | Status: Completed -> Enhanced ingestion to patching headers to mdio file instead of ingesting',
        'Ticket: "Move EBCDIC Scanner from Google to AWS" | Status: InProgress -> Migrating EBCDIC header scan LLM from GCP to AWS',
        'Ticket: "Point AWS test case data to the pipelines" | Status: InProgress -> Pointing AWS test case data to pipeline',
        'Ticket: "Implementation: Migrate 4C & FMB Map Services SPA Applications to AWS" | Status: InProgress -> Migrating 4C and FMB apps to AWS',
        'Ticket: "NES AWS Migration" | Status: InProgress -> Obs-data Migration from GCP to S3',
        '',
        `Ticket: "${title}" | Status: ${status} ->`,
      ].join('\n');

      const aiText = await callGemini(prompt);
      const suggestion = aiText
        ? aiText.replace(/^[-•o\s]+/, '').replace(/^["']|["']$/g, '').trim()
        : formatPptHeadline(title, status);

      return NextResponse.json({ suggestion, usedAi: Boolean(aiText) });
    }

    // type === 'valueadds'
    const tasks = Array.isArray(body.tasks) ? body.tasks : [];
    if (tasks.length === 0) {
      return NextResponse.json({ suggestion: 'NA', usedAi: false });
    }

    const taskListText = tasks
      .map((t: any) => `- [${t.status}] ${t.title}${t.detail ? ` (${t.detail})` : ''}`)
      .join('\n');

    const prompt = [
      'You are summarizing weekly engineering tasks into 1 to 3 concise "Value Adds" bullets for a client-facing executive PowerPoint slide.',
      'Focus on measurable business or engineering impact (latency reduction, automation, cost/cloud migration, reliability, UX improvement).',
      'If no task represents a notable value-add yet, reply with exactly: NA',
      'Otherwise return 1-3 plain lines (no bullet symbols), one per line, similar to:',
      'Reduced HUnit/VUnit metadata update time by ~90% through in-place MDIO patching instead of full reingestion.',
      'Improved LLM EBCDIC scan performance by reducing latency.',
      '',
      'This week tasks:',
      taskListText,
    ].join('\n');

    const aiText = await callGemini(prompt);
    if (aiText) {
      const cleaned = aiText
        .split(/\r?\n/)
        .map((l) => l.replace(/^[-•o*\d.)\s]+/, '').trim())
        .filter(Boolean)
        .slice(0, 3)
        .join('\n');
      return NextResponse.json({ suggestion: cleaned || 'NA', usedAi: true });
    }

    // Fallback when GEMINI_API_KEY is not set yet: summarize completed tasks if any
    const completed = tasks.filter((t: any) => t.status === 'Completed');
    const fallback =
      completed.length > 0
        ? completed.slice(0, 2).map((t: any) => formatPptHeadline(t.title, 'Completed')).join('\n')
        : 'NA';
    return NextResponse.json({ suggestion: fallback, usedAi: false });
  } catch (err: any) {
    return NextResponse.json({ error: err?.message || 'Suggestion failed' }, { status: 500 });
  }
}
