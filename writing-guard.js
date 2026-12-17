/* Only count changes to report prose. Never store the text or individual keys. */
(function (root) {
  const reasons = {
    scripted: "Repeated or large text changes sent by a script.",
    browser: "Writing activity in a browser reporting automation.",
    rapid: "Unusually rapid typing across the report.",
    field: "Unusually fast, uninterrupted writing in a single report field.",
    sections: "Rapid writing across multiple report fields without pauses or corrections.",
    sustained: "Sustained high-speed writing without pauses or corrections.",
    continuous: "Sustained typing with unusually uniform timing and no pauses or corrections.",
    bulk: "Repeated attempts to insert large blocks of text.",
    silent: "Substantial text appeared without corresponding input events."
  };

  function createRhythmCheck() {
    // Welford's running variance needs only the last time and aggregate values.
    let last, count = 0, mean = 0, m2 = 0;
    return function check(now, eligible) {
      const gap = now - last;
      if (!eligible || last === undefined || gap >= 1500 || gap < 0) {
        last = eligible ? now : undefined;
        count = mean = m2 = 0;
        return false;
      }
      last = now;
      const delta = gap - mean;
      mean += delta / ++count;
      m2 += delta * (gap - mean);
      const duration = count * mean;
      if (duration < 40000 || count < 160) return false;
      const variation = Math.sqrt(Math.max(0, m2 / count)) / mean;
      if (variation <= 0.18) return true;
      if (duration >= 90000 && count >= 300 && variation <= 0.33) return true;
      // A long stretch of irregular writing should not mask a later change.
      if (duration >= 120000) count = mean = m2 = 0;
      return false;
    };
  }

  // Count sustained writing even when typing speed varies between characters.
  // Keep only recent per-second counts. Field identifiers contain no student text.
  function createPaceCheck() {
    const recent = new Map();
    let fieldEvents = [];
    let last;
    return (now, field, eligible, added) => {
      if (!eligible || now - last >= 1500 || now < last) {
        recent.clear();
        fieldEvents = [];
      }
      last = now;
      if (!eligible) return null;
      fieldEvents = fieldEvents.filter(event => now - event.time <= 4000);
      if (field) {
        fieldEvents.push({ time: now, field, added });
        let characters = 0;
        for (const event of fieldEvents) {
          if (event.field === field) characters += event.added;
        }
        if (characters >= 35) return "field";
      }
      const sec = Math.floor(now / 1000);
      const bin = recent.get(sec) || new Map();
      bin.set(field, (bin.get(field) || 0) + added);
      recent.set(sec, bin);
      let total = 0;
      const counts = new Map();
      for (const [t, fields] of recent) {
        if (t <= sec - 30) {
          recent.delete(t);
          continue;
        }
        for (const [id, count] of fields) {
          total += count;
          if (id && t > sec - 25) counts.set(id, (counts.get(id) || 0) + count);
        }
      }
      let substantial = 0, across = 0;
      for (const count of counts.values()) {
        if (count >= 25) substantial++;
        across += count;
      }
      if (across >= 200 && substantial >= 3) return "sections";
      if (total >= 330) return "sustained";
      return null;
    };
  }

  function createDetector() {
    // Count by whole second, not by keystroke. Buckets never leave this tab.
    const buckets = new Map();
    const checkRhythm = createRhythmCheck();
    const checkPace = createPaceCheck();
    return function record({ now, added, trusted, automated, field, silent = false, exempt = false }) {
      const eligible = trusted && !silent && !exempt && added === 1;
      const continuous = checkRhythm(now, eligible);
      const pace = checkPace(now, field, trusted && !silent && !exempt && (added === 1 || added === 2), added);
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
      if (pace) return pace;
      if (continuous) return "continuous";
      return null;
    };
  }

  const api = { reasons, createDetector };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.WritingGuard = api;
})(typeof window !== "undefined" ? window : this);
