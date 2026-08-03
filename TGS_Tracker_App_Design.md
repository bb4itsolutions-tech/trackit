# TGS Weekly Tracking — Single Source of Truth Web App
### Design Document (v1)

---

## 1. Problem, restated

Right now the same underlying work (a task, a leave day, a % complete) gets typed **four separate times**:
1. Daily Status Tracker (row per person per day)
2. Weekly Health Tracker (aggregated hours/utilization + manual KPIs)
3. Weekly Update / Value-Add PPT (same tasks, grouped by workstream)
4. Leave Tracker (day-by-day grid)

Goal: one entry point. A user adds/edits/deletes a task or a leave day once; everything downstream regenerates itself.

---

## 2. What's derivable vs. what's genuinely manual input

This distinction drives the whole data model, so it's worth stating explicitly.

| Output | Derivable from Task entries? | Notes |
|---|---|---|
| Daily Status rows | ✅ It *is* the task log | Source of truth |
| Weekly Health — Work Hours, Utilization % | ✅ `AVERAGE(hours)/40` per resource per week | Pure computation |
| Weekly Health — Tasks/Deliverable IDs list | ✅ Roll-up of that week's Deliverable IDs | Pure computation |
| Weekly Health — # Client Deliverables, # Errors, # Escalations, # MoMs, # Meetings | ❌ Not present anywhere in task data today | Needs a small manual weekly form (5-6 numeric fields, one per team, once a week) |
| Weekly Health — Overall Status (Green/Amber/Red), Risks/Blockers, Additional Comments | ❌ Judgment call | Manual field, once a week |
| PPT bullets (InProgress/Completed, % complete) | ✅ *If* every task has a Workstream tag + % complete | See gap below |
| PPT "Overall Status" + "Dependency/Risk/Blockers" | ❌ Same as Weekly Health manual fields — should literally be the **same field**, reused | |
| Leave Tracker grid | ✅ If leave is logged as its own record type (not just a "Full Day Leave" task row) | Cleaner as a distinct Leave entity |
| Leave Tracker cost-center breakdown (SAP #, project, hours) | ✅ Roll-up of Task hours by project, if each task carries a cost-center/SAP-project tag | |

**Gap to close before automation works:** every task needs two extra fields that don't exist in the current sheet — a **Workstream** tag (Data Management / Data Platform / GIS / …) and a **% Complete** value. Right now those live only as free text in the PPT, typed by hand. Once tasks carry them, the PPT becomes 100% generated.

---

## 3. Core data model (single source of truth)

```
Users
 - id, name, email, role (Admin | Lead | Resource), team, manager_id

Accounts / Projects  (reference table — GIS(Dev)-DM, AEG, NES25, ...)
 - id, name, cost_center / SAP number

Workstreams  (reference table — user-managed tags, selected per task at entry time)
 - id, name              e.g. DM, GIS, Training, New Energy, Data Platform
 - show_in_ppt (boolean) e.g. Training = false by default; admin can toggle any
                          workstream in/out of the PPT export at any time

Tasks   (replaces Daily Status rows)
 - id, owner_id, reviewer, account_id, project
 - workstream_id  (user-selected dropdown at entry time, from Workstreams table)
 - deliverable_id, deliverable_title, deliverable_detail
 - date, week_label, hours
 - status (InProgress | Completed | Blocked)
 - percent_complete
 - planned_start_date, actual_end_date
 - created_at, updated_at, updated_by   (audit trail)

Leaves  (replaces Leave Tracker grid — separate from Tasks, not a fake task row)
 - id, user_id, date, hours, leave_type (Sick | Planned | Half day | Holiday | ...)
 - approved_by, status (Requested | Approved)

WeeklyManualMetrics   (the genuinely-manual KPIs, one row per team per week)
 - id, week_label, team_id
 - client_deliverables, client_errors, internal_errors, escalations
 - client_moms, client_moms_missed, onsite_moms, onsite_moms_missed
 - client_meetings, onsite_offshore_meetings
 - overall_status (Green|Amber|Red), offshore_challenges, additional_comments

--- Everything else (utilization %, hours per resource, PPT bullets,
    leave-tracker grid) is a VIEW/query over the above — never stored twice.
```

This is the key design principle: **Tasks and Leaves are the only tables anyone edits by hand day-to-day.** `WeeklyManualMetrics` is one small form filled once a week. Everything else — the three trackers and the PPT — is a generated artifact, not a data source.

---

## 4. Roles & hierarchy

| Role | Can do |
|---|---|
| **Admin** — Basha, Siva | Everything below, plus manage users/roles, edit reference tables (Accounts, Workstreams incl. `show_in_ppt`), edit/delete anyone's entries, trigger regeneration of any export |
| **Lead** — Basha, Siva (same two people, dual role for now) | View & edit their team's tasks and leaves, fill in `WeeklyManualMetrics` (pre-filled with last week's values as defaults, editable), approve leave requests, generate/export PPT and trackers |
| **Resource** — Varshini, Lavish, Harshath, Chandra | Add/edit/delete **their own** tasks and leave requests only, incl. picking Workstream per task from the dropdown; view own history; cannot see/edit manual KPI fields or others' data |
| *(optional, later)* **Client / Read-only** | View generated PPT/status only, no edit access |

Enforced via row-level security (owner_id = current user, or team = manager's team) rather than in application code alone — so it holds even if someone hits the API directly.

---

## 5. Architecture (deployable for free)

| Layer | Recommendation | Why |
|---|---|---|
| Database + Auth + Roles | **Supabase** (free tier: Postgres, Auth, Row-Level Security, Storage) | RLS maps directly onto the role table above; free tier is generous for a team of ~6-10 |
| Frontend | **Next.js**, deployed on **Vercel** (free tier) | Server-side rendering for fast forms, API routes for export generation |
| File generation | `exceljs` (xlsx) + `pptxgenjs` (pptx), run as serverless functions | Regenerates the exact same Daily Status / Weekly Health / Leave Tracker / PPT formats you use today, on demand or on a schedule (e.g. every Friday 5pm) |
| Storage of generated files | Supabase Storage (free tier) | Versioned copies of each week's exports, downloadable, historical |
| Notifications (optional) | Free tier email via Resend, or a Slack webhook | "Reminder: log your week by Friday" / "Weekly PPT generated" |

**Total cost: $0** at your team size on Supabase + Vercel free tiers. The only reason to ever pay is if you outgrow the free tier's row/bandwidth limits, which is unlikely at 6-10 users logging daily tasks.

**Alternative worth naming:** if your org already has Microsoft 365 (E3/E5) licensing, Power Apps + Power Automate + Dataverse/SharePoint would give you roles via Entra ID and native Excel/PPT export almost for free (already-paid-for license) with less custom code — but it needs IT/tenant approval, which sounded out of scope given "deployed for free" as a personal initiative. Flagging it here in case that changes.

---

## 6. How each existing tracker gets regenerated

- **Daily Status Tracker**: a filtered/sorted view of `Tasks`, exported to the exact same column layout, one tab per month, blank-row-per-user preserved.
- **Weekly Health Tracker**: `Tasks` grouped by resource for the week → hours, utilization formula reproduced exactly (`AVERAGE(hours)/40`), Deliverable IDs concatenated → merged with that week's `WeeklyManualMetrics` row for the KPI fields and Overall Status.
- **PPT**: `Tasks` for the week, grouped by `Workstream`, split into InProgress (with % complete) / Completed bullets, per workstream section — plus the same Overall Status / Risks text pulled from `WeeklyManualMetrics`. One deck, auto-built, matching your current slide layout.
- **Leave Tracker**: `Leaves` pivoted into the day-by-month grid per resource, plus the cost-center breakdown rolled up from `Tasks.hours` grouped by project/SAP code.

---

## 7. Rollout phases

1. **Design (this doc)** — confirm data model & roles
2. **Schema + auth** — Supabase tables, RLS policies, login for your ~6-8 users
3. **Task & Leave entry UI** — the only screens people use daily/weekly
4. **Weekly manual-metrics form** — one short form per team per week
5. **Export engine** — regenerate the 3 xlsx files + PPT on demand
6. **Website dashboard** (your item #5) — once 1-5 are solid, wrap it all in a status dashboard view

---

## 8. Decisions locked in

1. ✅ **Workstream is not inferred from Account/Project** — it's a dropdown the user picks per task at entry time. Seeded options: DM, GIS, Training, New Energy (+ Data Platform, pending confirmation below). Each workstream has a `show_in_ppt` toggle — **Training is off by default**; admin can flip any workstream's PPT visibility at any time.
2. ✅ **Weekly manual KPIs**: one combined entry per week (not per resource), filled by a Lead (Basha or Siva), pre-populated with last week's values as editable defaults.
3. ✅ **Roles**: Basha and Siva = Admin + Lead. Varshini, Lavish, Harshath, Chandra = Resource.

## 9. One remaining question

Your original PPT had 3 sections — **Data Management, Data Platform, GIS** — but the workstream list you gave has DM, GIS, Training, New Energy (no separate "Data Platform"). Should **Data Platform** stay as its own 5th selectable workstream (shown in PPT by default), or does it merge into DM going forward? Defaulting to "keep it as its own workstream" unless you say otherwise — it's just one row in a table, easy to change later.

Next step: schema + a clickable prototype of the Task entry form (with the Workstream dropdown, % complete, and leave logging), so you can see this in action before I wire up the exports.
