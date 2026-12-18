import { Task } from './types';

const VERB_FORMS: Record<string, { ing: string; past: string }> = {
  add: { ing: 'Adding', past: 'Added' },
  align: { ing: 'Aligning', past: 'Aligned' },
  analyze: { ing: 'Analyzing', past: 'Analyzed' },
  apply: { ing: 'Applying', past: 'Applied' },
  automate: { ing: 'Automating', past: 'Automated' },
  build: { ing: 'Building', past: 'Built' },
  check: { ing: 'Checking', past: 'Checked' },
  clean: { ing: 'Cleaning', past: 'Cleaned' },
  cleanup: { ing: 'Cleaning up', past: 'Cleaned up' },
  complete: { ing: 'Completing', past: 'Completed' },
  configure: { ing: 'Configuring', past: 'Configured' },
  connect: { ing: 'Connecting', past: 'Connected' },
  convert: { ing: 'Converting', past: 'Converted' },
  coordinate: { ing: 'Coordinating', past: 'Coordinated' },
  create: { ing: 'Creating', past: 'Created' },
  debug: { ing: 'Debugging', past: 'Debugged' },
  deliver: { ing: 'Delivering', past: 'Delivered' },
  deploy: { ing: 'Deploying', past: 'Deployed' },
  design: { ing: 'Designing', past: 'Designed' },
  develop: { ing: 'Developing', past: 'Developed' },
  document: { ing: 'Documenting', past: 'Documented' },
  enable: { ing: 'Enabling', past: 'Enabled' },
  enhance: { ing: 'Enhancing', past: 'Enhanced' },
  evaluate: { ing: 'Evaluating', past: 'Evaluated' },
  execute: { ing: 'Executing', past: 'Executed' },
  explore: { ing: 'Exploring', past: 'Explored' },
  export: { ing: 'Exporting', past: 'Exported' },
  extract: { ing: 'Extracting', past: 'Extracted' },
  finalize: { ing: 'Finalizing', past: 'Finalized' },
  fix: { ing: 'Fixing', past: 'Fixed' },
  generate: { ing: 'Generating', past: 'Generated' },
  handle: { ing: 'Handling', past: 'Handled' },
  implement: { ing: 'Implementing', past: 'Implemented' },
  import: { ing: 'Importing', past: 'Imported' },
  improve: { ing: 'Improving', past: 'Improved' },
  ingest: { ing: 'Ingesting', past: 'Ingested' },
  integrate: { ing: 'Integrating', past: 'Integrated' },
  investigate: { ing: 'Investigating', past: 'Investigated' },
  load: { ing: 'Loading', past: 'Loaded' },
  maintain: { ing: 'Maintaining', past: 'Maintained' },
  map: { ing: 'Mapping', past: 'Mapped' },
  migrate: { ing: 'Migrating', past: 'Migrated' },
  modify: { ing: 'Modifying', past: 'Modified' },
  monitor: { ing: 'Monitoring', past: 'Monitored' },
  move: { ing: 'Moving', past: 'Moved' },
  onboard: { ing: 'Onboarding', past: 'Onboarded' },
  optimize: { ing: 'Optimizing', past: 'Optimized' },
  patch: { ing: 'Patching', past: 'Patched' },
  perform: { ing: 'Performing', past: 'Performed' },
  plan: { ing: 'Planning', past: 'Planned' },
  point: { ing: 'Pointing', past: 'Pointed' },
  prepare: { ing: 'Preparing', past: 'Prepared' },
  process: { ing: 'Processing', past: 'Processed' },
  provision: { ing: 'Provisioning', past: 'Provisioned' },
  publish: { ing: 'Publishing', past: 'Published' },
  reduce: { ing: 'Reducing', past: 'Reduced' },
  refactor: { ing: 'Refactoring', past: 'Refactored' },
  refresh: { ing: 'Refreshing', past: 'Refreshed' },
  release: { ing: 'Releasing', past: 'Released' },
  remove: { ing: 'Removing', past: 'Removed' },
  replace: { ing: 'Replacing', past: 'Replaced' },
  resolve: { ing: 'Resolving', past: 'Resolved' },
  restructure: { ing: 'Restructuring', past: 'Restructured' },
  review: { ing: 'Reviewing', past: 'Reviewed' },
  run: { ing: 'Running', past: 'Ran' },
  schedule: { ing: 'Scheduling', past: 'Scheduled' },
  send: { ing: 'Sending', past: 'Sent' },
  setup: { ing: 'Setting up', past: 'Set up' },
  simplify: { ing: 'Simplifying', past: 'Simplified' },
  standardize: { ing: 'Standardizing', past: 'Standardized' },
  streamline: { ing: 'Streamlining', past: 'Streamlined' },
  support: { ing: 'Supporting', past: 'Supported' },
  sync: { ing: 'Syncing', past: 'Synced' },
  test: { ing: 'Testing', past: 'Tested' },
  track: { ing: 'Tracking', past: 'Tracked' },
  transfer: { ing: 'Transferring', past: 'Transferred' },
  troubleshoot: { ing: 'Troubleshooting', past: 'Troubleshooted' },
  tune: { ing: 'Tuning', past: 'Tuned' },
  update: { ing: 'Updating', past: 'Updated' },
  upgrade: { ing: 'Upgrading', past: 'Upgraded' },
  upload: { ing: 'Uploading', past: 'Uploaded' },
  validate: { ing: 'Validating', past: 'Validated' },
  verify: { ing: 'Verifying', past: 'Verified' },
  write: { ing: 'Writing', past: 'Wrote' },
};

// Map any form (base, -ing, past) back to the base key in VERB_FORMS
const ANY_FORM_TO_BASE: Record<string, string> = {};
for (const [base, forms] of Object.entries(VERB_FORMS)) {
  ANY_FORM_TO_BASE[base] = base;
  ANY_FORM_TO_BASE[forms.ing.toLowerCase()] = base;
  ANY_FORM_TO_BASE[forms.past.toLowerCase()] = base;
}

const INTERNAL_PREFIX_RE = /^(?:exxon|implementation|bug|feat|feature|task|story|spike|tgs|dev|ops|poc)\s*:\s*/i;

function normalizeTerms(text: string): string {
  return text
    .replace(/\bgoogle\s+cloud(?:\s+platform)?\b/gi, 'GCP')
    .replace(/\bgoogle\b/gi, 'GCP')
    .replace(/\baws\b/gi, 'AWS')
    .replace(/\bgcp\b/gi, 'GCP')
    .replace(/\bmdio\b/gi, 'MDIO')
    .replace(/\bebcdic\b/gi, 'EBCDIC')
    .replace(/\bllm\b/gi, 'LLM')
    .replace(/\bgis\b/gi, 'GIS')
    .replace(/\bs3\b/gi, 'S3')
    .replace(/\bui\b/gi, 'UI')
    .replace(/\bapi\b/gi, 'API')
    .replace(/\bdb\b/gi, 'DB')
    .replace(/\s+/g, ' ')
    .trim();
}

function adjustKnownLeadingVerb(phrase: string, status: Task['status']): string {
  const trimmed = phrase.trim();
  if (!trimmed) return trimmed;

  const targetForm = status === 'Completed' ? 'past' : 'ing';

  // Handle two-word phrasal verbs like "Set up" / "Setting up" / "Clean up" / "Cleaning up"
  const twoWordMatch = trimmed.match(/^(set\s+up|setting\s+up|clean\s+up|cleaning\s+up|cleaned\s+up)\b(.*)$/i);
  if (twoWordMatch) {
    const lead = twoWordMatch[1].toLowerCase().replace(/\s+/g, ' ');
    const rest = twoWordMatch[2];
    const base = lead.startsWith('set') ? 'setup' : 'cleanup';
    return `${VERB_FORMS[base][targetForm]}${rest}`;
  }

  const words = trimmed.split(/\s+/);
  const firstRaw = words[0];
  const firstLower = firstRaw.toLowerCase();
  const rest = words.slice(1).join(' ');

  // Only conjugate if the first word is an explicitly known verb.
  // Never blindly append "ing" or "ed" to nouns, acronyms, or hyphenated names (e.g., "Obs-data", "NES", "4C").
  const baseKey = ANY_FORM_TO_BASE[firstLower];
  if (!baseKey) {
    return trimmed;
  }

  const transformed = VERB_FORMS[baseKey][targetForm];
  return rest ? `${transformed} ${rest}` : transformed;
}

/**
 * Formats a deliverable title into a clean client-facing PPT bullet.
 * - If `customPptTitle` is provided, respects the author's wording (only adjusting tense if it begins with a known verb).
 * - If auto-formatting from `deliverableTitle`, strips internal prefixes, normalizes cloud/domain acronyms,
 *   and conjugates recognized leading verbs to -ing (InProgress/Blocked) or past tense (Completed).
 * - Never appends trailing periods or corrupts nouns/acronyms.
 */
export function formatPptHeadline(
  deliverableTitle: string,
  status: Task['status'],
  customPptTitle?: string | null
): string {
  const custom = customPptTitle?.trim();
  if (custom) {
    const cleanedCustom = custom
      .replace(/^[-•o*\s]+/, '')
      .replace(/\s*[-–—]\s*\d{1,3}\s*%?\s*$/, '')
      .replace(/\.+$/, '')
      .replace(/\s+/g, ' ')
      .trim();
    return adjustKnownLeadingVerb(cleanedCustom, status);
  }

  const stripped = deliverableTitle
    .trim()
    .replace(INTERNAL_PREFIX_RE, '')
    .replace(/\.+$/, '')
    .trim();
  const normalized = normalizeTerms(stripped);
  return adjustKnownLeadingVerb(normalized, status);
}
