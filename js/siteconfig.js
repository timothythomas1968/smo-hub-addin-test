// The Connected level's settings for a client's own add-in (Tim, 9 Dec 2026): the tenant ID, the app registration's client ID and the
// programme site, filled in by tools/build.py --tenant --client --site when the supplier builds the client's copy of the add-in. Every Hub
// the client opens then starts with them, so a new version of the Hub needs nothing typed. A Hub's own saved settings win.
// None of them is secret (they are in the leads' web page address too). Empty in the test build and in this source file.
export const SITE_DEFAULTS = {};

// The level this build is for (security review R11, Dec 2026): 3 includes the Connected level; tools/build.py --level 2 makes a
// build for Levels 1 and 2 with no sign-in, Graph or Teams files at all, and no Connected level screen.
export const LEVEL = 3;

// This copy's add-in ID, filled in by tools/build.py --id: a Hub opens its own add-in by itself, not another copy (autoopen.js).
export const ADDIN_ID = 'bd363564-91bc-40c1-a3f6-31d090fce9d7';
