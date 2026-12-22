const { test } = require("node:test");
const assert = require("node:assert/strict");
const { readFileSync } = require("node:fs");
const { join } = require("node:path");
const vm = require("node:vm");

// Load the browser's scripts in order, stopping just before the UI starts.
const elements = {};
const document = {
  getElementById: id => elements[id] ??= {
    children: [], lastChild: {}, setAttribute() {},
    parentElement: { classList: { toggle() {} } }
  }
};
const app = vm.createContext({ document });
for (const file of ["lessons.js", "studio.js", "lab.js"]) {
  const source = readFileSync(join(__dirname, file), "utf8");
  vm.runInContext(source.split(/^setupLessons\(\);/m)[0], app, { filename: file });
}
const { stateAt, positionTime, gravityFromSlope } = app;
const configure = vm.runInContext(`(degrees, L, g, m = .5) => {
  get("angle").value = degrees;
  get("length").value = Math.round(100 * L);
  get("gravity").value = Math.round(100 * g);
  mass = m;
  calculate();
  return period;
}`, app);

function near(actual, expected, tolerance = 1e-9) {
  assert.ok(Math.abs(actual - expected) <= tolerance, `${actual} ≠ ${expected} ± ${tolerance}`);
}

// Midpoint quadrature of the complete elliptic integral, independent of the app's AGM.
function referencePeriod(degrees, L, g) {
  const k = Math.sin(degrees * Math.PI / 360);
  const du = Math.PI / (2 * 512);
  let integral = 0;
  for (let i = 0; i < 512; i++) {
    integral += du / Math.sqrt(1 - (k * Math.sin((i + .5) * du)) ** 2);
  }
  return 4 * Math.sqrt(L / g) * integral;
}

test("Finite-amplitude period and gravity from the T² vs L slope", () => {
  for (const degrees of [-90, -45, -1, 0, 5, 30, 60, 90]) {
    for (const g of [1, 1.62, 3.71, 9.81, 25]) {
      const short = configure(degrees, .2, g);
      const long = configure(degrees, 2, g);
      near(short, referencePeriod(degrees, .2, g), 1e-12);
      near(long, referencePeriod(degrees, 2, g), 1e-12);
      if (!degrees) continue; // The limit T₀ exists but there is no oscillation at rest.
      const slope = (long ** 2 - short ** 2) / 1.8;
      const { estimate, corrected } = gravityFromSlope(slope);
      near(estimate, 4 * Math.PI ** 2 / slope);
      near(corrected, g);
      assert.ok(estimate < g);
    }
  }
});

test("Arc motion, energy, restoring acceleration and tension throughout a cycle", () => {
  for (const [degrees, L, g, m] of [[-90, .2, 25, 2], [-5, 2, 1.62, .1], [60, 1, 9.81, .5], [0, 1, 9.81, 2]]) {
    const T = configure(degrees, L, g, m);
    const A = degrees * Math.PI / 180;
    const energy = m * g * L * (1 - Math.cos(A));
    const h = T * 1e-5;
    near(stateAt(0).theta, A);
    near(stateAt(T / 2).theta, -A);
    for (let i = 0; i < 101; i++) {
      const t = (i + .5) * T / 101;
      const s = stateAt(t), before = stateAt(t - h), after = stateAt(t + h);
      near(s.x, L * s.theta);
      near(s.v, (after.x - before.x) / (2 * h), 1e-7);
      near(s.a, (after.v - before.v) / (2 * h), 1e-5);
      near(s.a, -g * Math.sin(s.theta));
      near(s.inward, s.v ** 2 / L);
      near(s.tension, m * g * (3 * Math.cos(s.theta) - 2 * Math.cos(A)), 1e-7);
      near(s.kinetic, m * s.v ** 2 / 2);
      near(s.potential + s.kinetic, energy, 1e-8);
      near(s.total, energy, 1e-8);
      near(stateAt(t + T / 2).x, -s.x);
      near(stateAt(T - t).v, -s.v);
    }
  }
});

test("A–G are equally spaced on the arc, with opposite velocities on return", () => {
  vm.runInContext('view = "phase"; get("origin").selectedIndex = 1;', app);
  for (const degrees of [-90, -10, 10, 90]) {
    const T = configure(degrees, 1, 9.81);
    for (let i = 0; i < 7; i++) {
      const outward = stateAt(positionTime(i, false));
      const back = stateAt(positionTime(i, true));
      near(outward.x, Math.abs(degrees) * Math.PI / 180 * (1 - i / 3));
      near(back.x, outward.x);
      near(back.v, -outward.v);
      if (i === 0 || i === 6) near(outward.v, 0);
      else assert.ok(outward.v * degrees < 0);
    }
    near(positionTime(3, false), T / 4);
    near(positionTime(3, true), 3 * T / 4);
    const crossing = stateAt(app.phaseOrigin());
    near(crossing.x, 0);
    assert.ok(crossing.v > 0);
  }
});

test("Four metronome beats take two periods and record 120/T bpm", () => {
  const T = configure(-60, 1, 9.81);
  const advance = vm.runInContext(`(t) => {
    elapsed = t;
    updateStudio(stateAt(t).theta);
    return beats;
  }`, app);
  vm.runInContext('view = "studio"; testing = true;', app);
  for (let i = 1; i <= 4; i++) {
    near(advance(i * T / 2 - .001), i - 1);
    near(advance(i * T / 2), i);
  }
  assert.ok(elements.testResult.textContent.includes((120 / T).toFixed(2) + " bpm"));
  assert.equal(app.matchingTrials().length, 1);
  near(app.matchingTrials()[0].T, T);
});

test("T² plot separates trials by gravity and amplitude, independent of mass and side", () => {
  const period = configure(-30, .96, 9.81);
  const rings = [], lines = [];
  let point;
  app.plot = () => ({
    c: { beginPath() {}, arc: (x,y) => rings.push([x,y]), stroke() {} },
    x: x => x, y: y => y, curve: fn => lines.push(fn(1)), marker: (x,y) => { point = [x,y]; }
  });
  const data = vm.runInContext("trials", app);
  const row = { L:.96, T:period, angle:-30, g:9.81, m:.5 };
  const saved = data.splice(0);
  try {
    data.push(row, {...row, angle:30, m:2}, {...row, g:1.62}, {...row, angle:5});
    app.periodPlot("ol");
    assert.equal(rings.length, 2);
    for (const [x,y] of [...rings, point]) {
      near(x, .96);
      near(y, period**2);
    }
    near(lines[0], period**2/.96);
    near(lines[1], 4*Math.PI**2/9.81);
  } finally {
    data.splice(0, data.length, ...saved);
    delete app.plot;
  }
});
