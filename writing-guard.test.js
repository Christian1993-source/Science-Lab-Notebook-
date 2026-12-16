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
  assert.equal(type(3300, 180), "continuous");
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
