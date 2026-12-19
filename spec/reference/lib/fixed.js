// Same pinned date as scripts/xml-snapshot.js.
const FIXED_DATE = new Date(Date.UTC(2020, 0, 1));
// A second, distinct date so a created/modified swap is visible in docProps/core.xml.
const FIXED_MODIFIED = new Date(Date.UTC(2020, 0, 2));

// Dates render in local time (e.g. in CSV), so references are generated with TZ pinned to UTC.
function pinTimezone() {
  const previous = process.env.TZ;
  process.env.TZ = 'UTC';
  return previous;
}

function restoreTimezone(previous) {
  if (previous === undefined) delete process.env.TZ;
  else process.env.TZ = previous;
}

module.exports = { FIXED_DATE, FIXED_MODIFIED, pinTimezone, restoreTimezone };
