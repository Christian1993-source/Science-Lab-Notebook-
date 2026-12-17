const test = require("node:test");
const assert = require("node:assert/strict");
const { createDetector } = require("./writing-guard.js");

function type(chars, seconds, overrides = {}) {
  const record = createDetector();
  for (let i = 0; i < chars; i++) {
    const reason = record({ now: i * seconds * 1000 / chars, added: 1, trusted: true, ...overrides });
    if (reason) return reason;
  }
  return null;
}

test("long reports in 44 seconds or three minutes pause for review", () => {
  assert.equal(type(7500, 44), "rapid");
  assert.equal(type(7500, 180), "rapid");
  assert.equal(type(3300, 180), "sustained");
});
test("ordinary writing, short answers and isolated bursts remain available", () => {
  const record = createDetector();
  let now = 0;
  for (let i = 0; i < 7500; i++) {
    now += [55, 210, 80, 135][i % 4];
    assert.equal(record({ now, added: 1, trusted: true }), null);
  }
  assert.equal(type(100, 44), null);
  assert.equal(type(120, 3), null);
  assert.equal(type(200, 1, { exempt: true }), null);
});
test("scripted typing, automated entry and unobserved growth are distinct signals", () => {
  assert.equal(type(24, 12, { trusted: false }), "scripted");
  assert.equal(type(40, 12, { automated: true }), "browser");
  assert.equal(type(1, 1, { added: 120, silent: true }), "silent");
  assert.equal(type(1, 1, { added: 200, trusted: false }), "scripted");
  assert.equal(type(1, 1, { added: 200 }), null);
});
test("expired events and deletions do not accumulate", () => {
  const record = createDetector();
  assert.equal(record({ now: 0, added: 23, trusted: false }), null);
  assert.equal(record({ now: 1, added: -50, trusted: false }), null);
  assert.equal(record({ now: 61000, added: 1, trusted: false }), null);
});
const review = require("./review-crypto");
test("teacher recovery authenticates password, incident and report contents", async () => {
  const config = await review.provision("fictional-teacher");
  const report = { id: "example", conclusion: "a".repeat(100000) };
  const copy = await review.seal(config, "A", report);
  assert.equal(copy.report, undefined);
  await assert.rejects(review.unlock(config, "class-password"));
  const key = await review.unlock(config, "fictional-teacher");
  assert.deepEqual(await review.open(key, copy), report);
  await assert.rejects(review.open(key, { ...copy, id: "B" }));
  new Uint8Array(copy.content)[0] ^= 1;
  await assert.rejects(review.open(key, copy));
});
test("repeated large insertions pause, while paste or dictation exemptions are ignored", () => {
  assert.equal(type(3, 15, { added: 130 }), "bulk");
  assert.equal(type(3, 15, { added: 130, exempt: true }), null);
});

test("continuous, evenly paced input is caught at moderate speeds", () => {
  assert.equal(type(220, 44), "continuous");
  assert.equal(type(720, 180), "continuous");
  assert.equal(type(150, 30), null);
  assert.equal(type(500, 100, { exempt: true }), null);
});

test("a longer regular run with modest timing variation pauses only after 90 seconds", () => {
  const record = createDetector();
  let now = 0;
  for (let i = 0; i <= 450; i++) {
    now += i % 2 ? 150 : 250;
    assert.equal(record({ now, added: 1, trusted: true }), i === 450 ? "continuous" : null);
  }
});

test("pauses, edits and composition interrupt continuous typing", () => {
  for (const interruption of ["pause", "delete", "composition"]) {
    const record = createDetector();
    let now = 0;
    for (let i = 0; i < 900; i++) {
      if (i % 100 === 0) {
        if (interruption === "pause") now += 2000;
        else record({ now, added: interruption === "delete" ? -1 : 1, trusted: true, exempt: interruption === "composition" });
      }
      now += 200;
      assert.equal(record({ now, added: 1, trusted: true }), null);
    }
  }
});

function sectionRun(gap, correction = false) {
  const record = createDetector();
  let now = 0;
  for (const [field, chars] of [["question", 68], ["independent", 67], ["dependent", 69]]) {
    now += gap;
    if (correction) record({now, added: -1, trusted: true, field});
    for (let i = 0; i < chars; i++) {
      now += [106, 140, 108, 122][i%4];
      const reason = record({now, added: 1, trusted: true, field});
      if (reason) return reason;
    }
  }
  return null;
}
test("fast writing across three fields is caught despite irregular intervals", () => {
  assert.equal(sectionRun(210), "sections");
  assert.equal(sectionRun(1600), null);
  assert.equal(sectionRun(210, true), null);
});
test("sustained high speed is distinct from short bursts or slower writing", () => {
  assert.equal(type(1410, 108), "sustained");
  assert.equal(type(465, 31), "sustained");
  assert.equal(type(310, 28), null);
});

test("rapid writing can trigger in any report field by itself", () => {
  for (const field of ["section-researchQuestion", "section-dpResearchQuestion", "section-conclusion", {}]) {
    const record = createDetector();
    for (let i = 0; i < 34; i++) {
      assert.equal(record({now: i * 60, added: 1, trusted: true, field}), null);
    }
    assert.equal(record({now: 34 * 60, added: 1, trusted: true, field}), "field");
    const typingWithPauses = createDetector();
    for (let i = 0; i < 135; i++) {
      assert.equal(typingWithPauses({now: i * 60 + Math.floor(i / 30) * 1600, added: 1, trusted: true, field}), null);
    }
  }
});

test("the four-second field limit counts characters across clock boundaries", () => {
  for (const size of [1, 2]) {
    const record = createDetector();
    let reason;
    for (let i = 0; i < 35; i += size) {
      reason = record({ now: 850 + i * 117, field: "question", trusted: true, added: Math.min(size, 35 - i) });
      if (i + size < 35) assert.equal(reason, null);
    }
    assert.equal(reason, "field");
  }
  const record = createDetector();
  for (let i = 0; i < 50; i++) {
    assert.equal(record({ now: 850 + i * 118, field: "question", trusted: true, added: 1 }), null);
  }
});
