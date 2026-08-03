# TGS Tracker — v1 prototype

This is the first working slice of the design: a single place to log tasks and leave,
with roles (Admin / Lead / Resource), that other exports (Weekly Health Tracker, PPT,
Leave Tracker, Daily Status Tracker) will be generated from.

**What's in this build:**
- Task entry (with the Workstream dropdown + % complete, as agreed)
- Leave entry + Lead approval
- Admin screen to add workstreams and toggle which ones show in the PPT (Training is off by default)
- A dashboard that previews the Weekly Health Tracker numbers (hours, utilization) and
  the PPT grouping, computed live from the tasks — proof that one entry can drive both

**Not built yet (next phase):** actually generating the .xlsx / .pptx files in the exact
existing layouts, and a scheduled Friday reminder. The dashboard above is the preview of
what those exports will contain — once you confirm it looks right, wiring up the real
file downloads is a small step from here.

---

## 1. Create a free Supabase project

1. Go to [supabase.com](https://supabase.com) → New project (free tier is enough for your team size).
2. Once it's created, open **SQL Editor** → New query, paste the contents of `supabase/schema.sql`, and run it.
   This creates all the tables (profiles, accounts, workstreams, tasks, leaves, weekly_manual_metrics)
   and the row-level security rules that enforce the Admin/Lead/Resource permissions.
3. Go to **Project Settings → API** and copy the **Project URL** and **anon public key**.

## 2. Create your six users

In Supabase: **Authentication → Users → Add user** (email + password) for each of:
Basha, Siva, Varshini, Lavish, Harshath, Chandra.

Then in **Table editor → profiles**, add one row per person linking to the user you just
created (copy their `id` from the Authentication tab):

| id | name | role | team |
|---|---|---|---|
| (Basha's auth id) | Basha | Admin | TGS |
| (Siva's auth id) | Siva | Admin | TGS |
| (Varshini's auth id) | Varshini | Resource | TGS |
| (Lavish's auth id) | Lavish | Resource | TGS |
| (Harshath's auth id) | Harshath | Resource | TGS |
| (Chandra's auth id) | Chandra | Resource | TGS |

(Basha and Siva are set to `Admin` here since you said they're both Admin+Lead for now —
the app treats `Admin` and `Lead` the same way for edit permissions.)

## 3. Run it locally

```bash
cp .env.example .env.local
# paste your Supabase URL + anon key into .env.local

npm install
npm run dev
```

Open http://localhost:3000 — you'll land on the login page.

## 4. Deploy for free

1. Push this folder to a new GitHub repo.
2. Go to [vercel.com](https://vercel.com) → New Project → import that repo (free tier).
3. In Vercel's project settings → Environment Variables, add the same two values from `.env.local`.
4. Deploy. Vercel gives you a free `*.vercel.app` URL — share that with the team.

Total cost: **$0** on both Supabase and Vercel free tiers at this team size.

---

## Where things stand vs. the full design

See `TGS_Tracker_App_Design.md` (shared earlier) for the full data model and roadmap.
This build covers roadmap step 3 (Task & Leave entry UI). Steps still ahead:
4. Weekly manual-metrics form (the Lead's once-a-week combined entry — errors, escalations, MoMs, etc.)
5. Export engine — regenerate the real .xlsx/.pptx files in your existing formats
6. The wrap-around status dashboard (your original "update it in the website" item)
