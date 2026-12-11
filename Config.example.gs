/**
 * Config.example.gs - copy this to a file named Config.gs and fill it in.
 *
 * Config.gs is excluded from version control on purpose: it holds the real
 * addresses of real supervisors. Keep it that way. Nothing else in this
 * repository needs to know who they are.
 *
 * Apps Script shares one global scope across the files of a project, so these
 * are visible to the main script without any import.
 */

// Who signs the letters. The line break is printed as written.
var COORDINATOR = 'Dr. A. N. Other\nCoordinator, Ph.D. Programme';

// A copy of every reminder lands here, as proof it went out. '' to disable.
var CC_TO = 'phd-office@example.ac.in';

// The monthly status note. Comma-separate to add more addresses.
var DIGEST_TO = 'phd-office@example.ac.in';

// The same supervisor is often spelt several ways across batches, so the
// canonical spelling is keyed off the address, which does not vary.
//
// This map is optional. A supervisor who is missing still gets their mail: the
// script falls back to the longest spelling found in the register itself, and
// only as a last resort to the bare address.
var CANON = {
  'first.supervisor@example.ac.in' : 'Dr. First Supervisor',
  'second.supervisor@example.com'  : 'Prof. Second Supervisor'
};
