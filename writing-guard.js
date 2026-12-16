/* Only count changes to report prose. Never store the text or individual keys. */
(function (root) {
  const reasons = {
    scripted: "Repeated or large text changes sent by a script.",
    browser: "Writing activity in a browser reporting automation.",
    rapid: "Unusually rapid typing across the report.",
    bulk: "Repeated attempts to insert large blocks of text.",
    silent: "Substantial text appeared without corresponding input events."
  };

  function createDetector() {
    // Count by whole second, not by keystroke. Buckets never leave this tab.
    const buckets = new Map();
    return function record({ now, added, trusted, automated, silent = false, exempt = false }) {
      if (exempt || added <= 0) return null;
      const second = Math.floor(now / 1000);
      for (const time of buckets.keys()) {
        if (time <= second - 60) buckets.delete(time);
      }
      const bucket = buckets.get(second) || { typed: 0, scripts: 0, automatic: 0, unseen: 0, bulk: 0 };
      buckets.set(second, bucket);
      if (silent) bucket.unseen += added;
      else if (!trusted) bucket.scripts += added;
      else if (added <= 2) bucket.typed += added;
      else if (added >= 120) bucket.bulk++;
      if (automated) bucket.automatic += added;

      let short = 0, minute = 0, scripts = 0, automatic = 0, unseen = 0, bulk = 0;
      for (const [time, counts] of buckets) {
        if (time > second - 10) short += counts.typed;
        minute += counts.typed;
        scripts += counts.scripts;
        automatic += counts.automatic;
        unseen += counts.unseen;
        bulk += counts.bulk;
      }
      // Heuristics for a teacher review, never a determination of authorship.
      if (scripts >= 24) return "scripted";
      if (automatic >= 40) return "browser";
      if (unseen >= 120) return "silent";
      if (bulk >= 3) return "bulk";
      if (short >= 250 || minute >= 1000) return "rapid";
      return null;
    };
  }

  const api = { reasons, createDetector };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.WritingGuard = api;
})(typeof window !== "undefined" ? window : this);
