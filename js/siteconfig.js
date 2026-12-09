// The Connected level's settings for a client's own add-in (Tim, 9 Dec 2026): the tenant ID, the app registration's client ID and the
// programme site, filled in by tools/build.py --tenant --client --site when the supplier builds the client's copy of the add-in. Every Hub
// the client opens then starts with them, so a new version of the Hub needs nothing typed. A Hub's own saved settings win.
// None of them is secret (they are in the leads' web page address too). Empty in the test build and in this source file.
export const SITE_DEFAULTS = {};
