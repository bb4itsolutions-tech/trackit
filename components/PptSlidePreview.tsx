'use client';

import { PptWorkstreamGroup } from '@/lib/exports';
import { formatPptHeadline } from '@/lib/pptFormat';
import { WeeklyManualMetrics } from '@/lib/types';

interface Props {
  kind: 'updates' | 'valueadds';
  weekStartISO: string;
  weekEndISO: string;
  leftGroups: PptWorkstreamGroup[];
  rightGroups: PptWorkstreamGroup[];
  metrics: WeeklyManualMetrics;
  resourceListText: string;
}

function formatOrdinalParts(iso: string): { mon: string; day: number; suf: string; year: number } {
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const [y, m, d] = iso.split('-').map(Number);
  const day = d || 1;
  const suf =
    day % 10 === 1 && day !== 11 ? 'st' : day % 10 === 2 && day !== 12 ? 'nd' : day % 10 === 3 && day !== 13 ? 'rd' : 'th';
  return { mon: months[(m || 1) - 1], day, suf, year: y || 2026 };
}

function WorkstreamBlock({ group, showUnderline }: { group: PptWorkstreamGroup; showUnderline: boolean }) {
  return (
    <div className="ppt-ws-block">
      <div className="ppt-ws-title">{group.name}</div>
      {showUnderline && <div className="ppt-dotted-line" />}
      <div className="ppt-ws-sections">
        {group.inProgress.length > 0 && (
          <div className="ppt-sec">
            <div className="ppt-sec-heading">• InProgress</div>
            <ul className="ppt-bullets">
              {group.inProgress.map((t) => (
                <li key={t.id}>
                  {formatPptHeadline(t.deliverable_title, t.status, t.ppt_title)} - {t.percent_complete}%
                </li>
              ))}
            </ul>
          </div>
        )}
        {group.blocked.length > 0 && (
          <div className="ppt-sec">
            <div className="ppt-sec-heading">• Blocked</div>
            <ul className="ppt-bullets">
              {group.blocked.map((t) => (
                <li key={t.id}>
                  {formatPptHeadline(t.deliverable_title, t.status, t.ppt_title)} - {t.percent_complete}%
                </li>
              ))}
            </ul>
          </div>
        )}
        {group.completed.length > 0 && (
          <div className="ppt-sec">
            <div className="ppt-sec-heading">• Completed</div>
            <ul className="ppt-bullets">
              {group.completed.map((t) => (
                <li key={t.id}>
                  {formatPptHeadline(t.deliverable_title, 'Completed', t.ppt_title)}
                </li>
              ))}
            </ul>
          </div>
        )}
      </div>
    </div>
  );
}

function OverallStatusSummary({
  status,
  additionalComments,
}: {
  status: WeeklyManualMetrics['overall_status'];
  additionalComments?: string | null;
}) {
  const bg = status === 'Green' ? '#00FF00' : status === 'Red' ? '#FF4D4D' : '#FFC000';
  const color = status === 'Red' ? '#fff' : '#000';
  const highlight = (word: string) => (
    <span style={{ backgroundColor: bg, color, padding: '0 3px', fontWeight: 600 }}>{word}</span>
  );

  const custom = additionalComments?.trim();
  if (custom) {
    const regex = new RegExp(`\\b(${status})\\b`, 'i');
    const match = custom.match(regex);
    if (match && match.index !== undefined) {
      return (
        <>
          {custom.slice(0, match.index)}
          {highlight(match[0])}
          {custom.slice(match.index + match[0].length)}
        </>
      );
    }
    return (
      <>
        Overall status is in &ldquo;{highlight(status)}&rdquo;. {custom}
      </>
    );
  }

  const suffix =
    status === 'Green'
      ? 'as the planned items are completed and delivered, all activities are moving ahead as planned.'
      : status === 'Amber'
      ? 'with minor schedule or dependency risks being actively monitored and mitigated.'
      : 'due to active blockers requiring immediate attention and resolution.';

  return (
    <>
      Overall status is in &ldquo;{highlight(status)}&rdquo; {suffix}
    </>
  );
}

export default function PptSlidePreview({
  kind,
  weekStartISO,
  weekEndISO,
  leftGroups,
  rightGroups,
  metrics,
  resourceListText,
}: Props) {
  const s = formatOrdinalParts(weekStartISO);
  const e = formatOrdinalParts(weekEndISO);

  const depLines = (metrics.offshore_challenges?.trim() || 'NA')
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);

  const rawVal = metrics.value_adds?.trim();
  const valLines = (rawVal && rawVal.length > 0 ? rawVal : 'NA')
    .split(/\r?\n/)
    .map((l) => l.replace(/^[-•o*\s]+/, '').trim())
    .filter(Boolean);
  const isValNA = valLines.length === 0 || (valLines.length === 1 && /^n\/?a\.?$/i.test(valLines[0]));

  return (
    <div className="ppt-slide">
      <div className="ppt-slide-title">
        {s.mon} {s.day}
        <sup>{s.suf}</sup> &ndash; {e.mon} {e.day}
        <sup>{e.suf}</sup>, {e.year}
      </div>

      <div className="ppt-slide-body">
        <div className="ppt-col-left">
          <div className="ppt-section-h">Work Status</div>
          {leftGroups.length === 0 ? (
            <div className="ppt-empty">No workstream updates logged for this week.</div>
          ) : (
            leftGroups.map((g, idx) => (
              <div key={g.name}>
                {idx > 0 && <div className="ppt-mid-divider" />}
                <WorkstreamBlock group={g} showUnderline={idx === 0} />
              </div>
            ))
          )}
        </div>

        <div className="ppt-col-divider" />

        <div className="ppt-col-right">
          <div className="ppt-right-top">
            {rightGroups.length === 0 ? (
              <div className="ppt-empty">No right-column workstream updates logged for this week.</div>
            ) : (
              rightGroups.map((g, idx) => (
                <div key={g.name}>
                  {idx > 0 && <div className="ppt-mid-divider" />}
                  <WorkstreamBlock group={g} showUnderline={idx === 0} />
                </div>
              ))
            )}
          </div>

          {kind === 'updates' ? (
            <div className="ppt-right-bottom">
              <div className="ppt-section-h">Overall Status</div>
              <div className="ppt-dotted-line" />
              <div className="ppt-overall-text">
                <OverallStatusSummary
                  status={metrics.overall_status}
                  additionalComments={metrics.additional_comments}
                />
              </div>
              <div className="ppt-dotted-line" />
              <div className="ppt-section-h" style={{ marginTop: 8 }}>Dependency / Risk / Blockers</div>
              <div className="ppt-dep-text">
                {depLines.map((line, i) => (
                  <div key={i}>{line}</div>
                ))}
              </div>
            </div>
          ) : (
            <div className="ppt-right-bottom">
              <div className="ppt-section-h">Value Adds</div>
              <div className="ppt-dotted-line" />
              {isValNA ? (
                <div className="ppt-val-na">NA</div>
              ) : (
                <ul className="ppt-bullets" style={{ marginTop: 6 }}>
                  {valLines.map((line, i) => (
                    <li key={i}>{line}</li>
                  ))}
                </ul>
              )}
            </div>
          )}
        </div>
      </div>

      <div className="ppt-slide-footer">
        <div className="ppt-footer-brand">
          <span style={{ color: '#c83e4d', fontWeight: 700 }}>AFFINE</span>
          <span style={{ color: '#14213d', fontWeight: 700, marginLeft: 8 }}>TGS</span>
        </div>
        <div className="ppt-footer-bar">
          <span>Resources: {resourceListText}</span>
        </div>
      </div>
    </div>
  );
}
