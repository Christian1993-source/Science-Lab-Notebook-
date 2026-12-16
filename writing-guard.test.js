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
  assert.equal(type(3300, 180), "rapid");
});
test("ordinary writing, short answers and isolated bursts remain available", () => {
  assert.equal(type(7500, 900), null);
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
