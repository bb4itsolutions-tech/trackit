import { Task } from './types';

const IRREGULAR_VERBS: Record<string, { ing: string; past: string }> = {
  add: { ing: 'Adding', past: 'Added' },
  apply: { ing: 'Applying', past: 'Applied' },
  build: { ing: 'Building', past: 'Built' },
  check: { ing: 'Checking', past: 'Checked' },
  clean: { ing: 'Cleaning', past: 'Cleaned' },
  cleanup: { ing: 'Cleaning up', past: 'Cleaned up' },
  complete: { ing: 'Completing', past: 'Completed' },
  configure: { ing: 'Configuring', past: 'Configured' },
  create: { ing: 'Creating', past: 'Created' },
  debug: { ing: 'Debugging', past: 'Debugged' },
  deploy: { ing: 'Deploying', past: 'Deployed' },
  develop: { ing: 'Developing', past: 'Developed' },
  enable: { ing: 'Enabling', past: 'Enabled' },
  enhance: { ing: 'Enhancing', past: 'Enhanced' },
  fix: { ing: 'Fixing', past: 'Fixed' },
  implement: { ing: 'Implementing', past: 'Implemented' },
  integrate: { ing: 'Integrating', past: 'Integrated' },
  migrate: { ing: 'Migrating', past: 'Migrated' },
  move: { ing: 'Moving', past: 'Moved' },
  optimize: { ing: 'Optimizing', past: 'Optimized' },
  point: { ing: 'Pointing', past: 'Pointed' },
  prepare: { ing: 'Preparing', past: 'Prepared' },
  refactor: { ing: 'Refactoring', past: 'Refactored' },
  remove: { ing: 'Removing', past: 'Removed' },
  resolve: { ing: 'Resolving', past: 'Resolved' },
  review: { ing: 'Reviewing', past: 'Reviewed' },
  run: { ing: 'Running', past: 'Ran' },
  send: { ing: 'Sending', past: 'Sent' },
  sent: { ing: 'Sending', past: 'Sent' },
  setup: { ing: 'Setting up', past: 'Set up' },
  support: { ing: 'Supporting', past: 'Supported' },
  test: { ing: 'Testing', past: 'Tested' },
  update: { ing: 'Updating', past: 'Updated' },
  upgrade: { ing: 'Upgrading', past: 'Upgraded' },
  validate: { ing: 'Validating', past: 'Validated' },
  verify: { ing: 'Verifying', past: 'Verified' },
  write: { ing: 'Writing', past: 'Wrote' },
};

const ING_TO_BASE: Record<string, string> = Object.fromEntries(
  Object.entries(IRREGULAR_VERBS).map(([base, forms]) => [forms.ing.toLowerCase(), base])
);

function transformLeadingVerb(phrase: string, status: Task['status']): string {
  const trimmed = phrase.trim();
  if (!trimmed) return trimmed;

  const prefixMatch = trimmed.match(/^([A-Za-z0-9_-]{2,20}:\s+)(.+)$/);
  const prefix = prefixMatch ? prefixMatch[1] : '';
  const body = prefixMatch ? prefixMatch[2] : trimmed;

  const words = body.split(/\s+/);
  const firstRaw = words[0];
  const firstLower = firstRaw.toLowerCase();
  const rest = words.slice(1).join(' ');

  const targetForm = status === 'Completed' ? 'past' : 'ing';
  const baseKey = ING_TO_BASE[firstLower] ?? firstLower;
  const known = IRREGULAR_VERBS[baseKey];

  let transformedFirst = firstRaw;
  if (known) {
    transformedFirst = known[targetForm];
  } else if (targetForm === 'ing' && !firstLower.endsWith('ing')) {
    if (firstLower.endsWith('e') && !firstLower.endsWith('ee')) {
      transformedFirst = firstRaw.slice(0, -1) + 'ing';
    } else {
      transformedFirst = firstRaw + 'ing';
    }
  } else if (targetForm === 'past' && !firstLower.endsWith('ed')) {
    if (firstLower.endsWith('ing')) {
      const stem = firstRaw.slice(0, -3);
      transformedFirst = stem + 'ed';
    } else if (firstLower.endsWith('e')) {
      transformedFirst = firstRaw + 'd';
    } else {
      transformedFirst = firstRaw + 'ed';
    }
  }

  // Capitalize first letter of transformed verb
  transformedFirst = transformedFirst.charAt(0).toUpperCase() + transformedFirst.slice(1);
  return `${prefix}${transformedFirst}${rest ? ` ${rest}` : ''}`;
}

export function formatPptHeadline(
  deliverableTitle: string,
  status: Task['status'],
  customPptTitle?: string | null
): string {
  const raw = (customPptTitle?.trim() || deliverableTitle).replace(/\.+$/, '');
  const phrased = transformLeadingVerb(raw, status);
  if (status === 'Completed') {
    return `${phrased}.`;
  }
  return phrased;
}
